/* 29/12/2026 17:29 (S72): nút Tăng thụt lề, Giảm thụt lề trong nhóm Căn chỉnh của Sheet – mỗi lần bấm chữ trong ô dời một bậc. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1500, height: 950 });
  const open = async (f) => { await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f); await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(400); };
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane) ';
  /** khoảng từ mép trái (phải) của ô tới chữ */
  const pos = (a) => page.$eval(`${G}td[data-a="${a}"]`, (td) => { const g = document.createRange(), w = document.createTreeWalker(td, 4), n = w.nextNode(); g.selectNodeContents(n); const q = g.getBoundingClientRect(), b = td.getBoundingClientRect(); return [Math.round(q.left - b.left), Math.round(b.right - q.right)]; });
  const go = async (a) => { await page.locator('.doc-host:not([hidden]) .namebox').first().fill(a); await page.keyboard.press('Enter'); await page.waitForTimeout(120); };
  const btn = (l) => page.locator(`.ribbon button[aria-label="${l}"]:visible`).first(), click = async (l) => { await btn(l).click(); await page.waitForTimeout(120); };
  const f = join(out, 'indent.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_print_same.py'), f, 'auto']); await open(f);
  step('Một ô: mỗi lần Tăng thụt lề dời vào một bậc đều nhau, Giảm trả về; ở mức 0 nút Giảm mờ');
  await go('A11'); const p0 = (await pos('A11'))[0]; expect.ok(await btn('Giảm thụt lề').isDisabled());
  await click('Tăng thụt lề'); const p1 = (await pos('A11'))[0]; await click('Tăng thụt lề'); const p2 = (await pos('A11'))[0];
  expect.ok(p1 > p0 + 5 && Math.abs(p2 - p1 - (p1 - p0)) <= 1, `bậc ${p0} → ${p1} → ${p2}`);
  await click('Giảm thụt lề'); expect.equal((await pos('A11'))[0], p1); await click('Giảm thụt lề'); expect.equal((await pos('A11'))[0], p0);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(150); expect.equal((await pos('A11'))[0], p1, 'Hoàn tác một bậc');
  step('Tệp Excel có ô căn giữa còn ghi mức thụt: hiện đúng giữa; Giảm thụt lề bỏ mức thụt, vẫn căn giữa; Tăng thì chuyển căn trái');
  for (const a of ['C22', 'C23']) { const q = await pos(a); expect.ok(Math.abs(q[0] - q[1]) <= 2, a + ' đúng giữa: ' + q); }
  await go('C22'); await click('Giảm thụt lề'); { const q = await pos('C22'); expect.ok(Math.abs(q[0] - q[1]) <= 2, 'vẫn giữa'); } expect.ok(await btn('Giảm thụt lề').isDisabled());
  await go('C23'); await click('Tăng thụt lề'); expect.ok((await pos('C23'))[0] <= p1 + 1);
  step('Nhiều ô: ô xuống dòng, ô căn phải (thụt từ bên phải), ô căn giữa (chuyển căn trái)');
  const b0 = (await pos('B5'))[0]; await go('B5:B7'); await click('Tăng thụt lề'); expect.ok((await pos('B5'))[0] > b0 + 5 && (await pos('B7'))[0] > b0 + 5);
  const r0 = (await pos('F3'))[1]; await go('F3'); await click('Tăng thụt lề'); expect.ok((await pos('F3'))[1] > r0 + 5, 'căn phải thụt từ phải vào');
  await go('C5'); await click('Tăng thụt lề'); expect.ok((await pos('C5'))[0] <= p1 + 1, 'căn giữa thành căn trái có thụt lề');
  await page.locator('.ribbon button[aria-label="Căn giữa"]:visible').first().click(); await page.waitForTimeout(120); const c = await pos('C5'); expect.ok(Math.abs(c[0] - c[1]) <= 2, 'Căn giữa bỏ thụt lề: ' + c);
  step('Chọn cả hàng rồi thụt lề: mọi ô có chữ trong hàng dời');
  const h0 = [(await pos('B10').catch(() => null)), await pos('A10')]; await page.locator(`${G}tbody tr[data-r="9"] th`).click(); await click('Tăng thụt lề'); expect.ok((await pos('A10'))[0] > h0[1][0] + 5);
  step('Bản in thụt đúng như lưới; lưu rồi mở lại vẫn còn');
  const now = []; for (const a of ['A10', 'A11', 'B5', 'F3']) now.push(await pos(a));
  await page.addStyleTag({ content: '.pp-scaled { zoom: 1 !important; }' }); await page.keyboard.press('Control+p'); await page.waitForSelector('.pp-pages .po-grid'); await page.waitForTimeout(500);
  const pr = await page.$eval('.pp-pages .po-grid', (t) => { const z = t.getBoundingClientRect().width / parseFloat(t.style.width), at = (r, k) => { const td = t.querySelectorAll('tr')[r].querySelectorAll('td')[k], g = document.createRange(); g.selectNodeContents(document.createTreeWalker(td, 4).nextNode()); const q = g.getBoundingClientRect(), b = td.getBoundingClientRect(); return [Math.round((q.left - b.left) / z), Math.round((b.right - q.right) / z)]; }; return [at(9, 0), at(10, 0), at(4, 1), at(2, 5)]; });
  [0, 1, 2].forEach((k) => expect.ok(Math.abs(pr[k][0] - now[k][0]) <= 2, `bản in ${pr[k]} / lưới ${now[k]}`)); expect.ok(Math.abs(pr[3][1] - now[3][1]) <= 2);
  await page.keyboard.press('Escape'); await page.waitForTimeout(300);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const g = join(out, 'indent-luu.xlsx'); await dl.saveAs(g);
  await open(g); const re = []; for (const a of ['A10', 'A11', 'B5', 'F3']) re.push(await pos(a)); expect.deepEqual(re, now);
};
