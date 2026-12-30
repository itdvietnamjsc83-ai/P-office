/* 30/12/2026 – các lỗi W165, W166 của Writer thử bằng ngón tay (người dùng dặn gộp cùng bản máy tính): giữ ngón trên hàng của bảng dài rồi Xóa, Chèn, Chọn hàng
   phải trúng hàng đó ở mọi trang, xóa liên tiếp được; kéo tay cầm qua đề mục, tên bảng, bảng rồi bỏ Gạch ngang bằng nút hoặc hộp Phông chữ phải ăn cả vùng. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
const { kit } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const { cx, p, errs, H, T, drag } = await kit({ page, baseURL });
  const long = join(out, 'bang-dai.docx'), struck = join(out, 'struck-m.docx');
  execFileSync('python3', ['-I', '-c', "import sys,docx\nd=docx.Document();t=d.add_table(90,3);t.style='Table Grid'\nfor i in range(90):\n  for c,x in enumerate((str(i),f'hàng {i}',f'ghi {i}')): t.cell(i,c).text=x\nd.add_paragraph('cuối');d.save(sys.argv[1])", long]);
  execFileSync('python3', ['-I', join(fixtures, 'make_struck_table.py'), struck]);
  const open = async (w, h, f) => {
    await p.setViewportSize({ width: w, height: h }); await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + (w < 600 ? 'phone' : 'tablet')); await p.waitForSelector('button.launch.open');
    const [fc] = await Promise.all([p.waitForEvent('filechooser'), p.locator('button.launch.open:visible').first().click()]); await fc.setFiles(f); await p.waitForSelector(H + '.body-ed table'); await p.waitForTimeout(1200);
  };
  const cell = (i) => p.locator(H + '.body-ed td').filter({ hasText: new RegExp(`^hàng ${i}$`) }).first();
  const hold = async (x, y) => { await T('touchStart', [[x, y]]); await p.waitForTimeout(1700); await T('touchEnd', []); await p.waitForTimeout(350); };
  const menu = async (n) => { await p.locator('.pop-menu [role="menuitem"]:visible').filter({ hasText: n }).first().tap(); await p.waitForTimeout(400); };
  const holdRow = async (i) => { await cell(i).evaluate((e) => e.scrollIntoView({ block: 'center' })); await p.waitForTimeout(250); const b = await cell(i).boundingBox(); await hold(b.x + 14, b.y + b.height / 2); };
  const undo = async () => { await p.locator('button[title^="Hoàn tác"]:visible, button[aria-label^="Hoàn tác"]:visible').first().tap(); await p.waitForTimeout(400); };
  const list = () => p.evaluate((H) => [...document.querySelector(H + '.body-ed table').rows].filter((r) => !r.classList.contains('pg-gap')).map((r) => [...r.cells].map((c) => c.textContent.trim()).find((x) => /^hàng \d/.test(x))?.slice(5) ?? '+').join(), H);
  const all = Array.from({ length: 90 }, (_, i) => String(i)), no = (...x) => all.filter((v) => !x.includes(+v)).join();
  for (const [name, w, h] of [['màn ngoài', 384, 832], ['màn trong', 816, 906]]) {
    step(name + ': bảng nhiều trang, giữ ngón trên hàng rồi Xóa, Chèn, Chọn hàng');
    await open(w, h, long); await p.waitForFunction(() => document.querySelectorAll('.pg-gap').length >= 1); expect.equal(await list(), all.join());
    for (const i of [10, 50, 82]) {
      await holdRow(i); await menu(/^Xóa hàng$/); expect.equal(await list(), no(i), `${name}: xóa hàng ${i}`);
      await holdRow(i + 3); await menu(/^Xóa hàng$/); expect.equal(await list(), no(i, i + 3), `${name}: xóa tiếp hàng ${i + 3}`); await undo(); await undo(); expect.equal(await list(), all.join(), name + ': Hoàn tác');
      await holdRow(i); await menu(/^Chèn hàng phía dưới$/); expect.equal(await list(), [...all.slice(0, i + 1), '+', ...all.slice(i + 1)].join(), `${name}: chèn dưới ${i}`); await undo();
      await holdRow(i); await menu(/^Chọn hàng$/); expect.equal(await p.evaluate(() => [...document.querySelectorAll('.body-ed td.tsel')].map((c) => c.textContent.trim()).join('|')), `${i}|hàng ${i}|ghi ${i}`, name + ': Chọn hàng');
      await holdRow(i - 4); await menu(/^Xóa nội dung ô$/); expect.equal(await list(), [...all.slice(0, i - 4), '+', ...all.slice(i - 3)].join(), `${name}: đang chọn hàng ${i} mà giữ ngón ở hàng ${i - 4} thì chỉ xóa chữ ô đó`); await undo();
    }
    step(name + ': kéo tay cầm từ đề mục xuống ô cuối rồi bỏ Gạch ngang bằng nút, bằng hộp Phông chữ');
    const at = (t, end) => p.evaluate(([H, t, end]) => { const tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); for (let n; (n = tw.nextNode());) if (n.data.includes(t)) { const r = document.createRange(); r.selectNodeContents(n); const q = [...r.getClientRects()], z = end ? q[q.length - 1] : q[0]; return { x: end ? z.right + 2 : z.left + 6, y: z.top + z.height / 2, h: z.height }; } }, [H, t, end]);
    const struckNow = () => p.evaluate((H) => { const o = [], tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); for (let n; (n = tw.nextNode());) { if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue; for (let e = n.parentElement; e && !e.matches('.body-ed'); e = e.parentElement) if (getComputedStyle(e).textDecorationLine.includes('line-through')) { o.push(n.data.trim()); break; } } return o.join(' | '); }, H);
    const left = 'Nửa đầu gạch | Đoạn sau bảng cũng gạch ngang';
    for (const how of ['nút', 'hộp Phông chữ']) {
      await open(w, h, struck); const a = await at('MÔ TẢ DỊCH VỤ'); await p.touchscreen.tap(a.x, a.y); await p.waitForTimeout(60); await p.touchscreen.tap(a.x, a.y); await p.waitForTimeout(350);
      expect.equal(await p.evaluate(() => getSelection().toString().trim()), 'MÔ', name + ': chạm đúp chữ cái đầu đoạn phải chọn từ đó, không sang đoạn trên');
      const he = await p.locator('.sel-h-e i').boundingBox(), z = await at('Hồ sơ quản lý', true); await drag(he.x + he.width / 2, he.y + he.height / 2, z.x, z.y + 14 + z.h / 2, 12); await p.waitForTimeout(900); // chạm trong 0,4 giây sau khi kéo thì trình duyệt coi là dừng đà trượt
      if (how === 'nút') { const s = p.locator(':is(.m-tabs, .t-tabs) button:visible', { hasText: /^Trang đầu$/ }); if (w < 600) { await s.tap(); await p.waitForTimeout(300); } const b = p.locator('button[title*="Gạch ngang"]:visible, button[aria-label*="Gạch ngang"]:visible').first(); await b.scrollIntoViewIfNeeded(); await b.tap(); }
      else { await hold(z.x - 14, z.y); await menu(/^Phông chữ/); const c = p.locator('.dlg label.check:visible').filter({ hasText: /^\s*Gạch ngang\s*$/ }).locator('input'); await c.scrollIntoViewIfNeeded(); expect.ok(await c.isChecked(), name + ': hộp Phông chữ thấy vùng đang gạch'); await c.tap(); await p.locator('.dlg button:text-is("OK")').tap(); }
      await p.waitForTimeout(400); expect.equal(await struckNow(), left, `${name}: bỏ gạch bằng ${how}`);
    }
  }
  step('Vùng chọn bắt đầu ở cuối đoạn trên (Shift+mũi tên): hộp Phông chữ vẫn thấy Gạch ngang');
  await p.evaluate((H) => { const ed = document.querySelector(H + '.body-ed'), tw = document.createTreeWalker(ed, 4); let a, b; for (let n; (n = tw.nextNode());) { if (n.data.startsWith('Đoạn mở đầu')) a = n; if (n.data.startsWith('Đoạn sau bảng')) b = n; } ed.focus(); getSelection().setBaseAndExtent(a, a.length, b, b.length); document.dispatchEvent(new Event('selectionchange')); }, H);
  await p.keyboard.press('Control+z'); await p.waitForTimeout(300);
  await p.evaluate((H) => { const ed = document.querySelector(H + '.body-ed'), tw = document.createTreeWalker(ed, 4); let a, b; for (let n; (n = tw.nextNode());) { if (n.data.startsWith('Đoạn mở đầu')) a = n; if (n.data.startsWith('Bảng: ')) b = n; } getSelection().setBaseAndExtent(a, a.length, b, b.length); document.dispatchEvent(new Event('selectionchange')); }, H);
  await p.waitForTimeout(200); await p.keyboard.press('Control+d'); await p.waitForSelector('.dlg'); expect.ok(await p.locator('.dlg label.check:visible').filter({ hasText: /^\s*Gạch ngang\s*$/ }).locator('input').isChecked(), 'ô Gạch ngang có dấu'); await p.keyboard.press('Escape');
  expect.equal(errs.join('|'), ''); await cx.close();
};
