/* 31/12/2026 20:42–20:48 (W181): "chọn đối tượng nào thì mọi cài đặt đối với đối tượng đấy nó phải hiển thị đúng ngữ cảnh", kể cả đối tượng nằm trong đối tượng;
   "tôi chọn hình nhưng nó lại đi xóa chữ là không đúng"; khung chọn bám theo hình khi căn. Một tài liệu đủ loại; với từng thứ được chọn: trạng thái mọi nút
   ở nhóm Phông chữ, Đoạn văn, Kiểu phải đúng thứ đó; bấm lệnh thì chỉ thứ đó đổi; phím delete của Mac (Backspace) xóa đúng thứ đang chọn. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path'), W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'ngu-canh.docx'), H = '.doc-host:not([hidden]) ', E = H + '.body-ed '; execFileSync('python3', ['-I', join(fixtures, 'make_context_doc.py'), f]);
  await page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
  await page.setViewportSize({ width: 1600, height: 1000 }); await W.openDocx(page, baseURL, f, /Đoạn cuối tài liệu/);
  const st = async () => { await page.waitForTimeout(180); return page.evaluate(() => { const on = (l) => { const b = [...document.querySelectorAll('.ribbon [aria-label="' + l + '"]')].find((x) => x.offsetParent); return !!b && (b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true'); };
    const al = [['Căn trái', 'trái'], ['Căn giữa', 'giữa'], ['Căn phải', 'phải'], ['Căn đều hai bên', 'đều']].filter(([l]) => on(l)).map((x) => x[1]).join('+'), v = (l) => { const e = [...document.querySelectorAll('.ribbon [aria-label="' + l + '"], .ribbon [title^="' + l + '"]')].find((x) => x.offsetParent); return e ? (e.value ?? e.querySelector('input, select')?.value ?? e.textContent).trim() : '?'; };
    return [al, ['Đậm', 'Nghiêng', 'Gạch chân'].filter(on).map((x) => x[0]).join(''), v('Phông chữ'), v('Cỡ chữ'), on('Danh sách dấu đầu dòng') ? 'chấm' : on('Danh sách đánh số') ? 'số' : '', [...document.querySelectorAll('.ribbon .gal-item.on')].filter((x) => x.offsetParent).map((x) => x.textContent.trim()).join('+')].join(' | '); }); };
  const home = async () => { await page.locator(H + 'nav.tabs button').filter({ hasText: /^Trang đầu$/ }).first().click(); await page.waitForTimeout(120); };
  const at = (tx) => page.evaluate(([E, tx]) => { const w = document.createTreeWalker(document.querySelector(E), 4); let n; while ((n = w.nextNode())) if (n.data.includes(tx)) { const r = document.createRange(); r.selectNodeContents(n); n.parentElement.scrollIntoView({ block: 'center' }); const q = r.getBoundingClientRect(); return { x: q.x + q.width / 2, y: q.y + q.height / 2, l: q.x, r: q.right }; } }, [E.trim(), tx]);
  const click = async (tx, o) => { const p = await at(tx); await page.waitForTimeout(80); const q = await at(tx); await page.mouse.click(q.x, q.y, o); return p; };
  const drag = async (a, b) => { const q0 = await at(a), p = await at(a), q = await at(b); void q0; await page.mouse.move(p.l + 1, p.y); await page.mouse.down(); await page.mouse.move((p.l + q.r) / 2, (p.y + q.y) / 2, { steps: 4 }); await page.mouse.move(q.r - 1, q.y, { steps: 4 }); await page.mouse.up(); };
  const bad = [], is = async (n, want) => { await home(); const g = await st(), a = g.split(' | '), w = want.split(' | '); if (w.some((x, i) => x !== '*' && x !== a[i])) bad.push(`${n}: hiện "${g}", đúng là "${want}"`); if (process.env.LOG) console.log('     ', n, '→', g); };
  const T = 'Times New Roman';

  step('Chữ: con trỏ, bôi một phần, bôi qua nhiều đoạn khác định dạng');
  await click('Đoạn trái thường'); await is('đoạn trái', `trái |  | ${T} | 13 |  | Normal`);
  await click('Đoạn giữa đậm'); await is('đoạn giữa đậm', `giữa | Đ | ${T} | 16 |  | Normal`);
  await click('Đoạn phải nghiêng'); await is('đoạn phải nghiêng', 'phải | N | Arial | 13 |  | Normal');
  await drag('Đoạn giữa đậm', 'Đoạn phải nghiêng'); await is('bôi hai đoạn khác nhau', ' |  |  |  |  | Normal');
  await drag('Đoạn trái thường', 'Đoạn giữa đậm'); await is('bôi thường và đậm', ` |  | ${T} |  |  | Normal`);
  await click('Mục dấu đầu dòng'); await is('mục dấu đầu dòng', `trái |  | ${T} | 13 | chấm | *`);
  await click('Mục đánh số'); await is('mục đánh số', `trái |  | ${T} | 13 | số | *`);
  await drag('Mục dấu đầu dòng', 'Mục đánh số'); await is('bôi hai loại danh sách', `trái |  | ${T} | 13 |  | `);
  await click('Đề mục lớn'); if (process.env.LOG) console.log(await page.evaluate(() => { const e = getSelection().anchorNode.parentElement, c = getComputedStyle(e); return [e.outerHTML.slice(0, 200), c.fontWeight, document.queryCommandState('bold')]; })); await is('đề mục (chữ tự đặt không đậm)', 'trái |  | * | 14 |  | Heading 1');

  step('Bảng: ô, vài ô, hàng, cột, cả bảng, bảng con');
  await click('Ô đậm giữa'); await is('chữ trong ô', `giữa | Đ | ${T} | 13 |  | Normal`);
  await click('Ô gạch chấm'); await is('danh sách trong ô', `trái |  | ${T} | 13 | chấm | *`);
  await click('Ô cỡ lớn'); await is('ô chữ lớn', 'trái |  | Arial | 20 |  | Normal');
  await drag('Ô đậm giữa', 'Ô đậm phải'); await is('hai ô', ` | Đ | ${T} | 13 |  | Normal`);
  const hot = async (sel, i) => { const b = await page.locator(sel).nth(i).boundingBox(); await page.mouse.click(b.x + b.width / 2, b.y + b.height / 2); };
  await click('Ô thường'); await hot('.tt-rowsel', 0); await is('cả hàng 1', ` | Đ | ${T} | 13 |  | Normal`);
  await click('Ô thường'); await hot('.tt-rowsel', 1); await is('cả hàng 2', `trái |  |  |  |  | `);
  await click('Ô thường'); await hot('.tt-colsel', 1); await is('cả cột 2', ` |  | ${T} | 13 |  | Normal`);
  await click('Ô thường'); await hot('.tt-handle', 0); await is('cả bảng', `trái |  |  |  |  | `);
  await page.keyboard.press('Control+e'); await is('cả bảng sau căn giữa', `giữa |  |  |  |  | `); await page.keyboard.press('Control+z'); await W.settle(page);
  step('Phím xóa trên các ô: vài ô, cả hàng, cả cột, cả bảng – trống hết ô đang chọn, ô khác và khung bảng giữ nguyên; Hoàn tác trả đủ; bàn phím Mac');
  const cellsOf = () => page.evaluate((E) => { const t = document.querySelector(E + 'table'); return [...t.rows].map((r) => [...r.cells].map((c) => (c.querySelector('img') ? 'ảnh ' : '') + c.textContent.replace(/[\u200b\u00a0]/g, '').trim())); }, E);
  const full = await cellsOf(), kill = async (n, pick, inSel) => { await pick(); await page.waitForTimeout(120); await page.keyboard.press('Backspace'); await W.settle(page, 300); const g = await cellsOf(), want = full.map((r, i) => r.map((v, j) => (inSel(i, j) ? '' : v))); if (JSON.stringify(g) !== JSON.stringify(want)) bad.push(`xóa ${n}: ${JSON.stringify(g)}`); await page.keyboard.press('Control+z'); await W.settle(page, 300); if (JSON.stringify(await cellsOf()) !== JSON.stringify(full)) bad.push(`xóa ${n}: Hoàn tác không đủ`); };
  await kill('hai ô', () => drag('Ô đậm giữa', 'Ô đậm phải'), (r, c) => r === 0 && c < 2);
  await kill('khối 2 × 2', () => drag('Ô đậm giữa', 'Ô thường'), (r, c) => r < 2 && c < 2);
  await kill('cả hàng 2', async () => { await click('Ô thường'); await hot('.tt-rowsel', 1); }, (r) => r === 1);
  await kill('hàng có ảnh, sơ đồ, bảng con', async () => { await click('Ô thường'); await hot('.tt-rowsel', 2); }, (r) => r === 2);
  await kill('cả cột 2', async () => { await click('Ô thường'); await hot('.tt-colsel', 1); }, (r, c) => c === 1);
  await kill('cả bảng', async () => { await click('Ô thường'); await hot('.tt-handle', 0); }, () => true);
  await click('Bảng con'); await is('chữ trong bảng con', `giữa | N | ${T} | 13 |  | Normal`);

  /** khung chọn trùng khít đối tượng (px màn hình) */
  const hug = async (n) => { const d = await page.evaluate(([E]) => { const b = document.querySelector('.obj-layer .obj-box')?.getBoundingClientRect(); if (!b) return 'không có khung'; let m = 1e9; document.querySelectorAll(E + '.wsh, ' + E + '.obj-group, ' + E + 'img').forEach((e) => { const q = e.getBoundingClientRect(); m = Math.min(m, Math.abs(q.left - b.left) + Math.abs(q.top - b.top) + Math.abs(q.right - b.right) + Math.abs(q.bottom - b.bottom)); }); return m; }, [E]); if (!(d < 2)) bad.push(`${n}: khung lệch hình ${d}`); };
  const text = () => page.$eval(E.trim(), (e) => e.textContent.replace(/[\u200b\s]+/g, ' ')), count = () => page.evaluate((E) => [document.querySelectorAll(E + '.wsh').length, document.querySelectorAll(E + 'img').length].join(), E);
  const alignAll = async (n, now) => { for (const [k, w] of [['Control+e', 'giữa'], ['Control+r', 'phải'], ['Control+l', 'trái']]) { await home(); if (!(await st()).startsWith(w)) await page.keyboard.press(k); await page.waitForTimeout(40); await hug(`${n} ${w}`); await is(`${n} căn ${w}`, `${w} | * | * | * | * | *`); } void now; };

  step('Sơ đồ, nhóm hình: bấm một lần là chọn cả hình, nút theo hình; căn, đậm, cỡ chữ; bấm nữa mới vào chữ');
  await click('Khảo sát'); await is('nhóm hình', `trái | Đ | * | 14 |  | Normal`); await hug('nhóm hình'); expect.ok(!(await page.locator('.po-caret:visible').count()), 'chọn cả hình thì không có con trỏ chữ');
  await alignAll('nhóm hình'); await page.keyboard.press('Control+b'); await is('nhóm hình bỏ đậm', `trái |  | * | 14 |  | Normal`); await page.keyboard.press('Control+z'); await W.settle(page);
  await click('Khảo sát'); await is('nhóm hình sau Hoàn tác', `* | Đ | * | 14 |  | *`);
  await click('Khảo sát'); await is('chữ trong nhóm', `giữa | Đ | * | 14 |  | *`); await page.keyboard.press('Control+l'); await is('chữ trong nhóm căn trái', `trái | Đ | * | 14 |  | *`);
  expect.equal(await page.evaluate(([E]) => { const e = [...document.querySelectorAll(E + '.wsh-tx [data-b]')].find((x) => x.textContent.includes('Yêu cầu')); return getComputedStyle(e).textAlign; }, [E]), 'center', 'chữ ô bên cạnh giữ nguyên');
  await page.keyboard.press('Escape'); await page.waitForTimeout(150); await is('Esc: về cả nhóm', `trái | Đ | * | 14 |  | *`);

  step('Hình có chữ, hộp văn bản, ảnh');
  await click('Hình tím'); await is('hình tím', `phải | N | * | 16 |  | Normal`); await hug('hình tím'); await alignAll('hình tím');
  await click('Hộp chữ'); await is('con trỏ trong hộp', `phải | G | * | 13 |  | *`); await page.keyboard.press('Control+e'); await is('chữ trong hộp căn giữa', `giữa | G | * | 13 |  | *`);
  const img = page.locator(E + 'img').first(); await img.scrollIntoViewIfNeeded(); await img.click(); await is('ảnh', `phải |  | * | * |  | Normal`); await hug('ảnh'); await alignAll('ảnh');

  step('Đối tượng trong ô bảng: ảnh, sơ đồ; chọn chúng thì căn trong ô');
  const im2 = page.locator(E + 'td img').first(); await im2.scrollIntoViewIfNeeded(); await im2.click(); await is('ảnh trong ô', `phải |  | * | * |  | Normal`); await alignAll('ảnh trong ô');
  await click('Hai'); await is('sơ đồ trong ô', `giữa |  | * | * |  | Normal`); await alignAll('sơ đồ trong ô');

  step('Gõ thêm phía trên: khung vẫn bám hình');
  await click('Yêu cầu'); await page.evaluate((E) => { const p = [...document.querySelectorAll(E + 'p')].find((x) => x.textContent === 'Đoạn trái thường'); p.style.marginBottom = '60px'; }, E); await page.waitForTimeout(150); await hug('sau khi đoạn trên đổi');

  step('Phím delete của Mac: chọn cả hình thì xóa hình, con trỏ trong chữ thì xóa chữ');
  for (const [n, pick, k] of [['nhóm hình', () => click('Khảo sát'), 'Backspace'], ['hình tím', () => click('Hình tím'), 'Backspace'], ['ảnh', async () => { await img.scrollIntoViewIfNeeded(); await img.click(); }, 'Backspace'], ['sơ đồ trong ô', () => click('Hai'), 'Delete']]) {
    await page.keyboard.press('Escape'); await click('Đoạn cuối tài liệu'); const a = await count(), t = await text(); await pick(); await page.waitForTimeout(150); await page.keyboard.press(k); await W.settle(page, 350); const b = await count();
    if (a === b) bad.push(`${n}: ${k} không xóa hình (chữ: ${(await text()) === t ? 'giữ nguyên' : 'bị xóa'})`); await page.keyboard.press('Control+z'); await W.settle(page, 400); if (await count() !== a) bad.push(`${n}: Hoàn tác không trả lại hình (${a} → ${await count()})`);
  }
  await click('Hộp chữ'); await page.keyboard.press('End'); const c0 = await count(); await page.keyboard.press('Backspace'); await page.waitForTimeout(200); expect.equal(await count(), c0, 'con trỏ trong hộp: hộp còn'); expect.ok(/Hộp ch(?!ữ)/.test(await text()), 'xóa đúng một chữ');
  expect.ok(!bad.length, '\n' + bad.join('\n'));
};
