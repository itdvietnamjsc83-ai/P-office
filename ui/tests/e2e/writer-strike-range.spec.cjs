/* 30/12/2026 11:19–11:21 (W166): bôi đen đề mục, tên bảng, bảng rồi bỏ Gạch ngang trong hộp Phông chữ thì chỉ một phần hết gạch.
   Lệnh phải ăn trên cả vùng chọn (chữ ngoài bảng, trong bảng, đề mục gạch theo kiểu), không đụng chữ ngoài vùng; lưu, mở lại vẫn vậy. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1500, height: 900 }); const H = '.doc-host:not([hidden]) ', bad = [];
  const f = join(out, 'struck.docx'); execFileSync('python3', ['-I', join(fixtures, 'make_struck_table.py'), f]);
  const open = async (x) => { await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(x); await page.waitForSelector(H + '.body-ed table'); await page.waitForTimeout(800); };
  // từng khúc chữ: có đường gạch vẽ qua không (đường gạch của thẻ bọc ngoài cũng vẽ qua chữ bên trong)
  const look = (kind = 'line-through') => page.evaluate(([H, kind]) => { const o = {}, tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); for (let n; (n = tw.nextNode());) { if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue; let s = false; for (let e = n.parentElement; e && !e.matches('.body-ed'); e = e.parentElement) if (getComputedStyle(e).textDecorationLine.includes(kind)) s = true; o[n.data.trim()] = s; } return o; }, [H, kind]);
  const pt = (t, end) => page.evaluate(([H, t, end]) => { const tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); for (let n; (n = tw.nextNode());) if (n.data.includes(t)) { const r = document.createRange(); r.selectNodeContents(n); const q = [...r.getClientRects()], z = end ? q[q.length - 1] : q[0]; return [end ? z.right - 1 : z.left + 1, z.top + z.height / 2]; } }, [H, t, end]);
  const drag = async (a, b) => { const p = await pt(a[0], a[1]), q = await pt(b[0], b[1]); await page.mouse.move(...p); await page.mouse.down(); await page.mouse.move((p[0] + q[0]) / 2, (p[1] + q[1]) / 2, { steps: 5 }); await page.mouse.move(...q, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(150); };
  const btn = async () => { await page.locator('.tabs button:text-is("Trang đầu"):visible').click(); await page.locator(H + '.ribbon button[title*="Gạch ngang"]:visible, ' + H + '.ribbon button[aria-label*="Gạch ngang"]:visible').first().click(); await page.waitForTimeout(300); };
  const box = (n) => page.locator('.dlg label.check:visible').filter({ hasText: new RegExp('^\\s*' + n + '\\s*$') }).locator('input');
  const dlg = async (fn) => { await page.keyboard.press('Control+d'); await page.waitForSelector('.dlg'); await fn(); await page.locator('.dlg button:text-is("OK")').click(); await page.waitForTimeout(350); };
  const OUT = ['Đoạn mở đầu không nằm trong vùng chọn', 'Đoạn kết không nằm trong vùng chọn'], HALF = ['Nửa đầu gạch', 'nửa sau không gạch'];
  const check = async (what, on, skip = [], kind) => { const l = await look(kind), w = Object.keys(l).filter((k) => !OUT.includes(k) && !HALF.includes(k) && !skip.includes(k) && l[k] !== on); if (w.length) bad.push(`${what}: ${w.length} khúc ${on ? 'chưa gạch' : 'còn gạch'}: ${w.slice(0, 4).join(' | ')}`); if (kind !== 'underline') for (const [k, v] of [[OUT[0], false], [OUT[1], false], [HALF[0], true], [HALF[1], false]]) if (l[k] !== v) bad.push(`${what}: chữ ngoài vùng chọn bị đổi: ${k}`); };
  const last = 'Đoạn sau bảng cũng gạch ngang', T = 'MÔ TẢ DỊCH VỤ', C = 'Hồ sơ quản lý';
  step('Mở tệp: đề mục gạch theo kiểu, nửa sau tự bỏ gạch thì không có đường gạch'); await open(f); await check('mở tệp', true);
  for (const [n, a, b, skip] of [['từ đề mục xuống ô cuối', [T, 0], [C, 1], [last]], ['từ ô cuối kéo lên đề mục', [C, 1], [T, 0], [last]], ['từ đề mục qua bảng tới đoạn sau', [T, 0], [last, 1], []], ['từ đoạn sau kéo lên đề mục', [last, 1], [T, 0], []]]) {
    step(`Kéo ${n}: bỏ Gạch ngang bằng hộp Phông chữ, bằng nút trên thanh lệnh, Hoàn tác`);
    await open(f); await drag(a, b);
    await dlg(async () => { if (!await box('Gạch ngang').isChecked()) bad.push(n + ': cả vùng đang gạch mà ô Gạch ngang không có dấu'); await box('Gạch ngang').uncheck(); });
    await check(n + ', hộp Phông chữ', false, skip);
    await page.keyboard.press('Control+z'); await page.waitForTimeout(350); await check(n + ', Hoàn tác', true, skip);
    await drag(a, b); await btn(); await check(n + ', nút', false, skip); await btn(); await check(n + ', bấm nút lần nữa', true, skip);
    await dlg(() => box('Gạch ngang đôi').check()); await check(n + ', gạch đôi', true, skip); await btn(); await check(n + ', bỏ gạch đôi', false, skip);
  }
  step('Vùng chọn bắt đầu ở cuối đoạn trên (Shift+mũi tên): ô Gạch ngang vẫn có dấu, bỏ được');
  await open(f); await page.evaluate(([H, a, b]) => { const tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); let x, y; for (let n; (n = tw.nextNode());) { if (n.data.includes(a)) x = n; if (n.data.includes(b)) y = n; } const e = x.parentElement.closest('p'); getSelection().setBaseAndExtent(e, e.childNodes.length, y, y.length); }, [H, OUT[0], T]);
  await dlg(async () => { if (!await box('Gạch ngang').isChecked()) bad.push('chọn từ cuối đoạn trên: ô Gạch ngang không có dấu'); await box('Gạch ngang').uncheck(); });
  if ((await look())[T]) bad.push('chọn từ cuối đoạn trên: đề mục còn gạch');
  step('Vùng chọn chỗ gạch chỗ không: ô Gạch ngang lưng chừng, không đụng tới thì giữ nguyên từng chữ; gạch chân không làm mất gạch ngang');
  await open(f); await page.locator(H + '.body-ed p').first().click(); await page.keyboard.press('Control+a');
  await dlg(async () => { if (!await box('Gạch ngang').evaluate((e) => e.indeterminate)) bad.push('vùng lẫn lộn: ô Gạch ngang phải lưng chừng'); await page.locator('.dlg .fd-list button:text-is("Đậm nghiêng")').click(); });
  await check('đổi đậm nghiêng', true);
  await page.keyboard.press('Control+u'); await page.waitForTimeout(300); await check('gạch chân cả tài liệu', true); await check('gạch chân cả tài liệu', true, [], 'underline');
  await dlg(async () => { const b = box('Gạch ngang'); await b.click(); if (await b.isChecked()) await b.click(); });
  const l = await look(); const left = Object.keys(l).filter((k) => l[k]); if (left.length) bad.push('bỏ gạch cả tài liệu, còn: ' + left.slice(0, 5).join(' | ')); await check('bỏ gạch ngang, gạch chân còn', true, [], 'underline').catch(() => {});
  step('Bỏ gạch một phần đề mục, lưu, mở lại: y như trước khi lưu');
  await open(f); await drag([T, 0], [C, 1]); await dlg(() => box('Gạch ngang').uncheck()); const s1 = await look();
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const g = join(out, 'struck-2.docx'); await dl.saveAs(g);
  await open(g); expect.deepEqual(await look(), s1, 'mở lại');
  expect.equal(bad.join('\n'), '', 'lệnh ăn trên cả vùng chọn');
};
