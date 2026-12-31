/* Trình chiếu tùy chỉnh (tạo, sửa, sắp thứ tự, nhân bản, xóa, chiếu, lưu và mở lại, dời và xóa trang gốc) và
   Diễn tập thời gian (đo từng trang, tạm dừng, đếm lại, lưu, tự chuyển trang theo thời gian đã lưu). */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', D = '.dlg[aria-label="Trình chiếu tùy chỉnh"]', F = '.dlg[aria-label="Định nghĩa trình chiếu tùy chỉnh"]';
  const tab = (n) => page.locator(H + `.tabs button:text-is("${n}")`).first().click();
  const rb = (l) => page.locator(H + `.ribbon button:has(.rb-label:text-is("${l}")):visible`).first().click();
  const f0 = join(out, 'cs0.pptx');
  execFileSync('python3', ['-I', '-c', `from pptx import Presentation
import sys
p=Presentation()
for t in ['Mở đầu','Doanh thu','Chi phí','Kế hoạch','Kết thúc']:
    s=p.slides.add_slide(p.slide_layouts[5]); s.shapes.title.text=t
p.save(sys.argv[1])`, f0]);
  const open = async (f) => { const b = page.locator('button.launch.open:visible').first(); const [c] = await Promise.all([page.waitForEvent('filechooser'), (await b.count()) ? b.click() : page.keyboard.press('Control+o')]); await c.setFiles(f); await page.waitForFunction((h) => document.querySelector(h + '.slide-stage')?.textContent.includes('Mở đầu'), H); };
  const save = async (n) => { const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const f = join(out, n); await d.saveAs(f); return f; };
  const pres = (f) => execFileSync('python3', ['-I', '-c', `import zipfile,sys,re
z=zipfile.ZipFile(sys.argv[1]); x=z.read('ppt/presentation.xml').decode(); r=z.read('ppt/_rels/presentation.xml.rels').decode()
ids=re.findall(r'<p:sldId [^>]*r:id="([^"]+)"',x)
print([(n,[ids.index(q) for q in re.findall(r'r:id="([^"]+)"',b)]) for n,b in re.findall(r'<p:custShow name="([^"]+)"[^>]*>(.*?)</p:custShow>',x)], x.index('custShowLst')>x.index('notesSz') if 'custShowLst' in x else '')`, f], { encoding: 'utf8' }).trim();
  const shown = () => page.locator('.show .show-slide').innerText();
  const at = (t) => page.waitForFunction((t) => document.querySelector('.show .show-slide')?.innerText.includes(t), t);
  const add = async (...n) => { for (const i of n) await page.locator(`${F} .cdef-row`).nth(i - 1).locator('input').check(); await page.click(`${F} button:has-text("Thêm")`); };
  const right = () => page.$$eval(`${F} [aria-label="Trang sẽ chiếu"] [role=option]`, (l) => l.map((x) => x.textContent.replace(/^\(?(\d+)[.)].*/, '$1')).join(','));

  await page.goto(baseURL + '#slide'); await page.waitForSelector('.slide-stage'); await open(f0);
  step('Tạo bản "Rút gọn": thêm trang 4, 2 rồi chuyển thứ tự, thêm trang 1 hai lần');
  await tab('Trình chiếu'); await rb('Trình chiếu tùy chỉnh'); await page.waitForSelector(D);
  expect.ok(await page.locator(`${D} button:text-is("Trình chiếu")`).isDisabled());
  await page.click(`${D} button:text-is("Mới…")`); await page.fill(`${F} input[aria-label="Tên bản trình chiếu"]`, 'Rút gọn & nhanh');
  expect.ok(await page.locator(`${F} button:text-is("OK")`).isDisabled(), 'chưa có trang thì chưa bấm OK được');
  await add(2, 4); await add(1); expect.equal(await right(), '2,4,1');
  await page.locator(`${F} [aria-label="Trang sẽ chiếu"] [role=option]`).nth(1).click(); await page.click(`${F} button[aria-label="Chuyển lên"]`); expect.equal(await right(), '4,2,1');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-def.png' });
  await page.click(`${F} button:text-is("OK")`); expect.ok((await page.locator(`${D} .cshow-list`).textContent()).includes('Rút gọn & nhanh (3 trang)'));

  step('Nhân bản, sửa bản sao (bỏ trang 1), tên trùng bị chặn');
  await page.click(`${D} button:text-is("Nhân bản")`); await page.click(`${D} button:text-is("Sửa…")`);
  await page.locator(`${F} [aria-label="Trang sẽ chiếu"] [role=option]`).nth(2).click(); await page.click(`${F} button[aria-label="Bỏ khỏi danh sách"]`); expect.equal(await right(), '4,2');
  await page.fill(`${F} input[aria-label="Tên bản trình chiếu"]`, 'rút gọn & nhanh'); expect.ok(await page.locator(`${F} button:text-is("OK")`).isDisabled());
  await page.fill(`${F} input[aria-label="Tên bản trình chiếu"]`, 'Bản hai trang'); await page.click(`${F} button:text-is("OK")`);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-list.png' });

  step('Chiếu bản "Rút gọn": đúng thứ tự 4, 2, 1 rồi hết; bài gốc không đổi');
  await page.locator(`${D} .cshow-list [role=option]`).first().click(); await page.click(`${D} button:text-is("Trình chiếu")`);
  await at('Kế hoạch'); await page.keyboard.press('ArrowRight'); await at('Doanh thu'); await page.keyboard.press('ArrowRight'); await at('Mở đầu');
  await page.keyboard.press('ArrowLeft'); await at('Doanh thu'); await page.keyboard.press('g'); expect.equal(await page.locator('.show-grid .sg-item').count(), 3); await page.locator('.show-grid .sg-item').nth(2).click(); await at('Mở đầu');
  await page.keyboard.press('ArrowRight'); await page.waitForSelector('.show-end'); await page.keyboard.press('Escape'); await page.waitForSelector('.show', { state: 'detached' });

  step('Lưu và mở lại: còn đủ hai bản, đúng thứ tự; dời và xóa trang gốc thì các bản theo đúng trang');
  const s1 = await save('cs1.pptx'); expect.equal(pres(s1), "[('Rút gọn &amp; nhanh', [3, 1, 0]), ('Bản hai trang', [3, 1])] True");
  await page.goto('about:blank'); await page.goto(baseURL + '#slide'); await page.waitForSelector('.slide-stage'); await open(s1);
  await page.locator(H + '.thumb').nth(1).click(); await page.keyboard.press('Delete'); // xóa trang Doanh thu
  await page.waitForFunction((h) => document.querySelectorAll(h + '.thumb').length === 4, H);
  expect.equal(pres(await save('cs2.pptx')), "[('Rút gọn &amp; nhanh', [2, 0]), ('Bản hai trang', [2])] True");
  await page.keyboard.press('Control+z'); await page.waitForFunction((h) => document.querySelectorAll(h + '.thumb').length === 5, H);
  await tab('Trình chiếu'); await page.locator(H + '.ribbon button:has(.rb-label:text-is("Trình chiếu tùy chỉnh"))').locator('xpath=following-sibling::button | self::button').last().click();
  await page.locator('.pop-menu .pm-label', { hasText: 'Bản hai trang' }).click(); await at('Kế hoạch'); await page.keyboard.press('ArrowRight'); await at('Doanh thu'); await page.keyboard.press('Escape');
  await page.waitForSelector('.show', { state: 'detached' });

  step('Xóa một bản rồi Hoàn tác thì bản đó trở lại');
  await rb('Trình chiếu tùy chỉnh'); if (!(await page.locator(D).count())) await page.locator('.pop-menu .pm-label', { hasText: 'Quản lý' }).click();
  await page.waitForSelector(D); await page.click(`${D} button:text-is("Xóa")`); expect.equal(await page.locator(`${D} [role=option]`).count(), 1); await page.click(`${D} button:text-is("Đóng")`);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(200); expect.ok(pres(await save('cs3.pptx')).includes('Rút gọn'));

  step('Diễn tập: thanh đếm từng trang và tổng; tạm dừng thì đứng yên; đếm lại chỉ xóa phần của trang này');
  await rb('Diễn tập thời gian'); await at('Mở đầu'); await page.waitForSelector('.reh-bar');
  const T = () => page.locator('.reh-t').innerText(), S = () => page.locator('.reh-sum').innerText();
  await page.waitForFunction(() => document.querySelector('.reh-t').textContent === '0:00:02'); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-reh.png' });
  await page.click('.reh-bar button[aria-label="Tiếp"]'); await at('Doanh thu'); expect.equal(await T(), '0:00:00'); expect.ok(/0:00:02/.test(await S()));
  await page.waitForFunction(() => document.querySelector('.reh-t').textContent === '0:00:01'); await page.click('.reh-bar button[aria-label="Tạm dừng đếm"]'); await page.waitForTimeout(1300); expect.equal(await T(), '0:00:01');
  await page.click('.reh-bar button[aria-label="Đếm lại trang này"]'); expect.equal(await T(), '0:00:00'); expect.ok(/0:00:02/.test(await S()));
  await page.click('.reh-bar button[aria-label="Đếm tiếp"]'); await page.waitForFunction(() => document.querySelector('.reh-t').textContent === '0:00:01');
  for (const t of ['Chi phí', 'Kế hoạch', 'Kết thúc']) { await page.keyboard.press('ArrowRight'); await at(t); } await page.keyboard.press('ArrowRight');
  const A = '.dlg[aria-label="Lưu thời gian diễn tập"]'; await page.waitForSelector(A); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-ask.png' }); await page.click(`${A} button:text-is("Lưu")`);
  await page.waitForSelector('.sorter'); const cap = await page.$$eval('.sorter .num', (l) => l.map((x) => /· (\d+)s/.exec(x.textContent)?.[1])); expect.deepEqual(cap.slice(2), ['1', '1', '1']); expect.ok(+cap[0] === 2 && +cap[1] <= 2, cap.join());

  step('Trình chiếu thật tự chuyển trang theo thời gian đã lưu; diễn tập lại rồi Không lưu thì thời gian cũ giữ nguyên');
  await page.keyboard.press('F5'); await at('Mở đầu'); await at('Chi phí'); await page.keyboard.press('Escape'); await page.waitForSelector('.show', { state: 'detached' });
  await rb('Diễn tập thời gian'); await page.waitForSelector('.reh-bar'); await page.keyboard.press('Escape'); await page.click(`${A} button:text-is("Không lưu")`); await page.waitForSelector('.show', { state: 'detached' });
  expect.deepEqual(await page.$$eval('.sorter .num', (l) => l.map((x) => /· (\d+)s/.exec(x.textContent)?.[1])), cap);
  void shown;
};
