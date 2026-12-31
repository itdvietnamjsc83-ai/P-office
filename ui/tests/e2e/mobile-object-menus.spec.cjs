/* W171, W172 bằng ngón tay (31/12/2026): giữ ngón vào ảnh, đầu trang, dòng mục lục, đường kẻ bảng chỉ hiện lệnh của đối tượng đó; bảng lệnh nằm trọn màn hình, cuộn được;
   cắt ảnh bằng ngón tay; gõ sửa ngay trong mục lục. Màn ngoài và màn trong. */
const { join } = require('node:path'), { execFileSync } = require('node:child_process'), { kit } = require('./lib/focus.cjs'), W = require('./lib/wedit.cjs');
const PY = `
import sys, io, zlib, struct
from docx import Document
from docx.shared import Cm
d = Document(); d.sections[0].header.paragraphs[0].text = 'Tên cơ quan'
def png(w, h):
    raw = b''.join(b'\\0' + b''.join([(b'\\xff\\0\\0', b'\\0\\xff\\0', b'\\0\\0\\xff', b'\\xff\\xff\\0')[x * 4 // w] for x in range(w)]) for _ in range(h))
    c = lambda t, b: struct.pack('>I', len(b)) + t + b + struct.pack('>I', zlib.crc32(t + b)); return b'\\x89PNG\\r\\n\\x1a\\n' + c(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + c(b'IDAT', zlib.compress(raw)) + c(b'IEND', b'')
d.add_paragraph('Đoạn mở đầu'); d.add_picture(io.BytesIO(png(200, 100)), width=Cm(12)); d.add_paragraph('Đoạn sau ảnh')
t = d.add_table(3, 3); t.style = 'Table Grid'
for r in t.rows:
    for c in r.cells: c.text = 'ô'
for x in ('Một', 'Hai', 'Ba'): d.add_heading(x, 1); d.add_paragraph('Nội dung ' + x)
d.save(sys.argv[1])`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const f = join(out, 'mobile-objects.docx'); execFileSync('python3', ['-I', '-c', PY, f]);
  // cùng tệp có thêm mục lục (chèn bằng bản máy tính)
  const g = join(out, 'mobile-objects-toc.docx'); await W.openDocx(page, baseURL, f, /Đoạn mở đầu/); await W.caretAt(page, /^Đoạn mở đầu/, 'start'); const D = '.doc-host:not([hidden]) ';
  await page.click(`${D}nav.tabs button.tab:text-is("Tham chiếu")`); await page.click(`${D}.ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-caret`); await page.click('.pop-menu button:has-text("chỉ cấp 1")'); await W.settle(page, 600); await W.saveDocx(page, g); await page.goto('about:blank');
  const { cx, p, errs, H, T, open } = await kit({ page, baseURL }); p.setDefaultTimeout(8000);
  const hold = async (x, y) => { await T('touchStart', [[x, y]]); await p.waitForTimeout(1750); await T('touchEnd', []); await p.waitForTimeout(350); };
  const drag = async (x, y, dx, dy) => { await T('touchStart', [[x, y]]); for (let i = 1; i <= 6; i++) { await T('touchMove', [[x + (dx * i) / 6, y + (dy * i) / 6]]); await p.waitForTimeout(25); } await T('touchEnd', []); await p.waitForTimeout(300); };
  const box = async (s) => { const l = p.locator(H + s).first(); await l.evaluate((e) => e.scrollIntoView({ block: 'center' })); await p.waitForTimeout(250); return l.boundingBox(); };
  const names = () => p.locator('.pop-menu').first().innerText();
  const inside = async (who) => { const v = p.viewportSize(), m = p.locator('.pop-menu').first(), b = await m.boundingBox(); expect.ok(b.x >= -1 && b.y >= -1 && b.x + b.width <= v.width + 1 && b.y + b.height <= v.height + 1, `${who}: bảng lệnh tràn màn hình ${JSON.stringify(b)}`);
    const s = await m.evaluate((e) => { const q = [e, ...e.querySelectorAll('*')].find((x) => x.scrollHeight > x.clientHeight + 2 && /auto|scroll/.test(getComputedStyle(x).overflowY)); const it = [...e.querySelectorAll('[role="menuitem"]')].pop(); if (q) q.scrollTop = 1e5; const r = it.getBoundingClientRect(), y = e.getBoundingClientRect(); if (q) setTimeout(() => { q.scrollTop = 0; }); return r.bottom <= y.bottom + 1; }); expect.ok(s, who + ': cuộn không tới lệnh cuối'); await p.waitForTimeout(100); };
  const cmd = async (t) => { const i = p.locator('.pop-menu [role="menuitem"]:visible').filter({ hasText: t }).first(); await i.scrollIntoViewIfNeeded(); await i.tap(); await p.waitForTimeout(300); };
  const close = async () => { for (let i = 0; i < 5 && await p.locator('.pop-menu').count(); i++) { await p.keyboard.press('Escape'); await p.waitForTimeout(120); } };
  for (const [name, w, h] of [['màn ngoài', 360, 740], ['màn trong', 816, 906]]) {
    await open(w, h, '', f); await p.waitForTimeout(700);
    step(`${name}: giữ ngón vào ảnh, cắt xén bằng ngón tay, hoàn tác`);
    let b = await box('.body-ed img'); const w0 = await p.locator(H + '.body-ed img').evaluate((e) => e.offsetWidth); await hold(b.x + b.width / 2, b.y + b.height / 2); const t = await names(); expect.match(t, /Cắt xén/); expect.ok(!/Phông chữ|Đoạn văn…|Mô hình/.test(t), t); await inside(name + ' ảnh');
    if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}-${w}-1.png` });
    await cmd(/^\s*Cắt xén/); await p.locator('.crop-box').waitFor(); const k = await p.locator('.crop-h.w').boundingBox(), sc = b.width / w0; expect.ok(k.width >= 28, 'tay nắm cắt quá nhỏ cho ngón: ' + k.width); const hs = await p.locator('.crop-h').evaluateAll((l) => l.map((x) => Math.round(x.getBoundingClientRect().width))); expect.equal(new Set(hs).size, 1, 'tám tay nắm cùng cỡ: ' + hs);
    await drag(k.x + k.width / 2, k.y + k.height / 2, b.width / 4, 0); if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}-${w}-2.png` });
    const e = await p.locator(H + '.body-ed p', { hasText: 'Đoạn sau ảnh' }).boundingBox(); await p.touchscreen.tap(e.x + e.width - 10, e.y + e.height / 2); await p.waitForTimeout(500); expect.equal(await p.locator('.crop-box').count(), 0);
    const w1 = await p.locator(H + '.body-ed img').evaluate((x) => x.offsetWidth); expect.ok(Math.abs(w1 / w0 - 0.75) < 0.05, `${w0} → ${w1} (${sc})`);
    step(`${name}: giữ ngón vào đầu trang chưa mở: mở luôn, hiện lệnh đầu trang`);
    b = await box('.body-ed p'); const hd = await p.evaluate((H) => { const w = document.createTreeWalker(document.querySelector(H + '.writer-scroll'), 4); let n; while ((n = w.nextNode())) if (n.data.includes('Tên cơ quan') && n.parentElement.getClientRects().length && !n.parentElement.closest('.body-ed')) { const r = document.createRange(); r.selectNode(n); const q = r.getBoundingClientRect(); return [q.left + q.width / 2, q.top + q.height / 2]; } }, H);
    await hold(...hd); expect.ok(await p.locator('.pop-menu').count(), 'không có bảng lệnh đầu trang'); expect.match(await names(), /[Đđ]ầu trang/); await inside(name + ' đầu trang'); if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}-${w}-3.png` }); expect.equal(await p.locator('.obj-box').count(), 0, 'ảnh thân bài vẫn đang chọn'); await close(); await p.keyboard.press('Escape'); await p.waitForTimeout(400);
    step(`${name}: giữ ngón giữa ô là lệnh bảng, giữ sát đường kẻ là lệnh đường kẻ`);
    b = await box('.body-ed td'); await hold(b.x + b.width / 2, b.y + b.height / 2); expect.match(await names(), /Bảng|bảng|ô/); await inside(name + ' ô'); await close();
    b = await box('.body-ed td'); await hold(b.x + b.width - 1, b.y + b.height / 2); expect.match(await names(), /[Đđ]ường/, await names()); await close();
  }
  for (const [name, w, h] of [['màn ngoài', 360, 740], ['màn trong', 816, 906]]) {
    step(`${name}: giữ ngón vào dòng mục lục, sửa chữ tại chỗ; ô gõ nằm trên bàn phím`); await open(w, h, '', g); await p.waitForTimeout(700);
    const R = '.toc .toc-row', b = await box(R + ' .toc-t'), INP = H + 'textarea.toc-inp'; await hold(b.x + 8, b.y + b.height / 2); expect.match(await names(), /Mục lục · dòng cấp 1/i); await inside(name + ' mục lục'); if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}-${w}-4.png` });
    await cmd(/^\s*Sửa chữ dòng này/); await p.locator(INP).waitFor(); expect.ok(await p.locator(INP).evaluate((e) => e === document.activeElement), 'ô gõ chưa nhận bàn phím');
    await p.setViewportSize({ width: w, height: Math.round(h * 0.55) }); await p.waitForTimeout(500); const q = await p.locator(INP).boundingBox(); expect.ok(q && q.y > 0 && q.y + q.height < h * 0.55, 'bàn phím che ô gõ ' + JSON.stringify(q)); if (process.env.SHOT) await p.screenshot({ path: `${process.env.SHOT}-${w}-5.png` });
    await p.locator(INP).fill('Phần một'); await p.keyboard.press('Enter'); await p.waitForTimeout(300); if (await p.locator(INP).count()) await p.keyboard.press('Escape'); await p.waitForTimeout(400); expect.match(await p.locator(H + R).first().innerText(), /Phần một/); expect.match(await p.locator(H + '.body-ed h1').first().innerText(), /^Một/);
    await p.setViewportSize({ width: w, height: h });
  }
  expect.equal(errs.join('|'), ''); await cx.close();
};
