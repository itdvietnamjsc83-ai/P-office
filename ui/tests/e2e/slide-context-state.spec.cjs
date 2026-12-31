/* 31/12/2026 20:46 (P19): "chọn đối tượng nào thì mọi cài đặt đối với đối tượng đấy nó phải hiển thị đúng ngữ cảnh", kể cả đối tượng nằm trong đối tượng, trên trang chiếu.
   Tiêu đề, danh sách, hình có chữ, hình trống, nhiều hình, nhóm, đường nối, ảnh, bảng: nút đúng thứ đang chọn; bấm lệnh hoặc phím delete của Mac chỉ tác động thứ đó. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'ngu-canh.pptx'); execFileSync('python3', ['-I', join(fixtures, 'make_slide_context.py'), f]);
  await page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' })); await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f); await page.waitForSelector('.slide-stage .sl-tbl td'); await page.waitForTimeout(500);
  const S = '.slide-stage .slide ', bad = [], key = async (k) => { await page.keyboard.press(k); await page.waitForTimeout(150); };
  const st = () => page.evaluate(() => { const v = (l) => [...document.querySelectorAll(`.ribbon [aria-label="${l}"]`)].find((x) => x.offsetParent), on = (l) => { const b = v(l); return !!b && (b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true'); }, val = (l) => { const e = v(l); return e ? String(e.value ?? e.querySelector('input, select')?.value ?? e.textContent).trim() : '?'; };
    return [['Căn trái', 'Căn giữa', 'Căn phải', 'Căn đều'].filter(on).join('+'), ['Đậm', 'Nghiêng', 'Gạch chân'].filter(on).map((x) => x[0]).join(''), val('Phông'), val('Cỡ phông'), on('Dấu đầu dòng') ? 'chấm' : on('Đánh số') ? 'số' : ''].join(' | '); });
  const home = async () => { await page.locator('.doc-host:not([hidden]) nav.tabs button', { hasText: /^Trang đầu$/ }).first().click(); await page.waitForTimeout(130); };
  const is = async (n, want) => { await home(); const a = await st(), x = a.split(' | '); if (want.split(' | ').some((v, i) => v !== '*' && v !== x[i])) bad.push(`${n}: nút hiện "${a}", đúng là "${want}"`); if (process.env.LOG) console.log('     ', n, '→', a); };
  const at = (tx) => page.evaluate(([S, tx]) => { const w = document.createTreeWalker(document.querySelector(S), 4); let n; while ((n = w.nextNode())) if (n.data.includes(tx)) { const r = document.createRange(); r.selectNodeContents(n); const b = r.getBoundingClientRect(), h = n.parentElement.closest('[data-sh], .ph'), q = h?.getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2, id: h?.dataset.sh, q: q && [q.x, q.y, q.width, q.height] }; } return null; }, [S, tx]);
  /** chọn cả hình: bấm sát mép khung */
  const pick = async (tx, o) => { const p = await at(tx); await page.mouse.move(p.q[0] + p.q[2] / 2, p.q[1] + 1); if (o) await page.keyboard.down('Shift'); await page.mouse.click(p.q[0] + p.q[2] / 2, p.q[1] + 1); if (o) await page.keyboard.up('Shift'); await page.waitForTimeout(150); };
  const caret = async (tx) => { const p = await at(tx); await page.mouse.click(p.x, p.y); await page.waitForTimeout(150); if (!(await page.evaluate(() => document.activeElement?.isContentEditable))) { await page.mouse.dblclick(p.x, p.y); await page.waitForTimeout(150); await key('ArrowLeft'); } };
  const clear = async () => { for (let i = 0; i < 3; i++) await key('Escape'); };
  const pic = () => page.evaluate((S) => Object.fromEntries([...document.querySelectorAll(S + '[data-sh], ' + S + '.ph')].map((e, i) => { const w = document.createTreeWalker(e, 4), t = []; let n; while ((n = w.nextNode())) { const c = getComputedStyle(n.parentElement); if (n.data.trim()) t.push([n.data, c.fontWeight, c.fontStyle, c.textAlign, c.fontSize].join('/')); } return [t[0]?.split('/')[0] || e.dataset.sh || i, t.join(' + ')]; })), S);
  const only = async (n, was, names) => { const now = await pic(), c = [...new Set([...Object.keys(was), ...Object.keys(now)])].filter((k) => was[k] !== now[k]); if (c.sort().join() !== [...names].sort().join()) bad.push(`${n}: đổi [${c}], đúng là [${names}]`); };

  step('Chữ trong khung: tiêu đề, từng mục danh sách, chữ trong hình');
  await caret('Tiêu đề trang'); await is('tiêu đề', 'Căn giữa |  | Calibri | 44 | '); await clear();
  await caret('Mục một'); await is('mục một', 'Căn trái |  | Calibri | * | chấm'); await caret('Mục hai đậm'); await is('mục hai', 'Căn trái | Đ | Calibri | * | chấm');
  await key('ControlOrMeta+a'); await is('bôi cả danh sách', 'Căn trái |  | Calibri | * | chấm'); await key('ControlOrMeta+b'); await is('cả danh sách sau đậm', 'Căn trái | Đ | Calibri | * | chấm'); await key('ControlOrMeta+z'); await clear();
  await caret('Hình phải'); await is('chữ trong hình phải', 'Căn phải | Đ | Arial | 20 | '); await clear();

  step('Cả hình, nhiều hình, nhóm, hình trống, đường nối, ảnh');
  await pick('Hình phải'); await is('hình phải', 'Căn phải | Đ | Arial | 20 | '); await clear();
  await pick('Hình trái'); await is('hình trái', 'Căn trái | N | Arial | 20 | '); await clear();
  await pick('Hình phải'); await pick('Hình trái', true); await is('hai hình khác kiểu', ' |  | Arial | 20 | ');
  { const v = await pic(); await key('ControlOrMeta+e'); await only('căn giữa hai hình', v, ['Hình phải', 'Hình trái']); await is('hai hình sau căn giữa', 'Căn giữa |  | Arial | 20 | '); await key('ControlOrMeta+z'); await only('Hoàn tác căn hai hình', v, []); }
  await clear(); await page.screenshot({ path: join(out, 'slide-context-state.png') });
  await pick('Con một'); await is('nhóm', 'Căn giữa |  | Arial |  | ');
  { const v = await pic(); await key('ControlOrMeta+b'); await only('đậm cả nhóm', v, ['Con một']); await is('nhóm sau đậm', 'Căn giữa | Đ | Arial |  | '); await key('ControlOrMeta+z'); await only('Hoàn tác đậm nhóm', v, []); } await clear();
  const other = await page.evaluate((S) => [...document.querySelectorAll(S + '[data-sh]')].filter((e) => !e.textContent.trim() && !e.querySelector('td')).map((e) => { const b = (e.querySelector('svg, img') ?? e).getBoundingClientRect(); return [e.dataset.sh, b.x + b.width / 2, b.y + b.height / 2, e.querySelector('img') ? 'ảnh' : b.height < 30 ? 'đường nối' : 'hình trống']; }), S);
  expect.equal(other.length, 3, 'ảnh, đường nối, hình trống: ' + JSON.stringify(other));
  for (const [, x, y, n] of other) { await page.mouse.click(x, y); await page.waitForTimeout(150); await is(n, n === 'hình trống' ? '* | * | * | * | *' : ' |  |  |  | '); await clear(); }

  step('Bảng: chữ trong ô, cả bảng');
  await caret('Bảng 11'); await is('ô tiêu đề', 'Căn trái | Đ | Calibri | 18 | '); await clear(); await caret('Bảng 21'); await is('ô thường', 'Căn trái |  | Calibri | 18 | '); await key('Escape'); await is('cả bảng', 'Căn trái |  | Calibri | 18 | '); await clear();

  step('Phím delete của Mac: con trỏ trong chữ thì xóa một chữ; chọn cả hình, nhiều hình, nhóm, ảnh, bảng thì xóa đúng thứ đó');
  { const v = await pic(); await caret('Hình phải'); await key('End'); await key('Backspace'); await clear(); const n = await pic(); expect.ok(Object.keys(n).includes('Hình phả'), JSON.stringify(n)); await key('ControlOrMeta+z'); await only('Hoàn tác xóa chữ', v, []);
    for (const l of [['Hình phải'], ['Hình phải', 'Hình trái'], ['Con một']]) { await clear(); for (const [i, x] of l.entries()) await pick(x, i > 0); await key('Backspace'); await only('xóa ' + l, v, l); await key('ControlOrMeta+z'); await only('Hoàn tác xóa ' + l, v, []); }
    await clear(); for (const [id, x, y, m] of other) { await page.mouse.click(x, y); await page.waitForTimeout(120); await key('Backspace'); expect.equal(await page.locator(`${S}[data-sh="${id}"]`).count(), 0, m + ' chưa xóa'); await key('ControlOrMeta+z'); expect.equal(await page.locator(`${S}[data-sh="${id}"]`).count(), 1, m + ' chưa về'); await clear(); }
    await caret('Bảng 21'); await key('Escape'); await key('Backspace'); await only('xóa bảng', v, ['Bảng 11']); await key('ControlOrMeta+z'); await only('Hoàn tác xóa bảng', v, []); }
  expect.ok(!bad.length, '\n' + bad.join('\n'));
};
