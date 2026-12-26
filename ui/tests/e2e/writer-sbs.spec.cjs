/* L9 (P2): Xem › Cửa sổ › Xem song song như Word: chọn tài liệu (hộp So sánh song song / mở tài liệu khác), tài liệu kia hiện
   ở ngăn phải sửa được (đồng bộ với tab của nó), Cuộn đồng bộ, Đặt lại vị trí cửa sổ, kéo đổi độ rộng, tắt; đóng tài liệu kia thì tự tắt. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])';
  const fileB = join(out, 'sbs-ban-b.docx');
  execFileSync('python3', ['-I', '-c', `
import sys, docx
d = docx.Document()
for i in range(1, 121): d.add_paragraph(f'Bản B – dòng {i}: nội dung để cuộn so sánh.')
d.save(sys.argv[1])`, fileB]);

  await page.goto(baseURL + '#writer');
  await page.waitForSelector(`${H} .body-ed`);
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = Array.from({ length: 120 }, (_, i) => `<p>Bản A – dòng ${i + 1}: nội dung gốc.</p>`).join('');
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(400);
  const nameA = (await page.$eval('.doc-tab.on .dt-name', (e) => e.textContent)).replace(/ •$/, '');
  const tab = (name) => page.click(`${H} nav.tabs button.tab:text-is("${name}")`);
  const btn = (label) => `${H} .ribbon button:has(.rb-label:text-is("${label}"))`;
  const disabled = (label) => page.$eval(btn(label), (b) => b.disabled);
  const pressed = (label) => page.$eval(btn(label), (b) => b.classList.contains('on') || b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true');

  step('Xem › Cửa sổ: Cuộn đồng bộ, Đặt lại vị trí cửa sổ mờ khi chưa xem song song; chỉ có một tài liệu → hộp So sánh song song báo chưa có tài liệu khác');
  await tab('Xem');
  expect.ok(await disabled('Cuộn đồng bộ') && await disabled('Đặt lại vị trí cửa sổ'));
  await page.click(btn('Xem song song'));
  const D = '.dlg[aria-label="So sánh song song"]';
  await page.waitForSelector(D);
  expect.ok((await page.$eval(D, (d) => d.textContent)).includes('Chưa có tài liệu Writer nào khác'));

  step('Mở tài liệu khác… (DOCX) → tab mới, tài liệu gốc hiện ở ngăn phải và sửa được');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click(`${D} button:has-text("Mở tài liệu khác…")`)]);
  await ch.setFiles(fileB);
  await page.waitForSelector('.doc-tab.on:has-text("sbs-ban-b.docx")', { timeout: 10000 });
  await page.waitForSelector(`${H} .writer-sbs[aria-label="Xem song song: ${nameA}"] iframe.writer-sbs-pane`, { timeout: 10000 });
  const frame = await (await page.$(`${H} iframe.writer-sbs-pane`)).contentFrame();
  await frame.waitForFunction(() => document.querySelector('.body-ed')?.textContent.includes('Bản A – dòng 120'), null, { timeout: 15000 });
  expect.ok(!(await frame.$('.ribbon')), 'ngăn phải chỉ hiện tài liệu (không Ribbon)');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent.includes('Bản B – dòng 120'), null, { timeout: 10000 });
  await tab('Xem');
  expect.ok(await pressed('Xem song song'), 'nút Xem song song sáng');
  expect.ok(!(await disabled('Cuộn đồng bộ')) && await pressed('Cuộn đồng bộ'), 'Cuộn đồng bộ bật sẵn');
  const box = await page.$eval(`${H} .writer-scroll`, (e) => e.getBoundingClientRect().width);
  const boxR = await page.$eval(`${H} .writer-sbs`, (e) => e.getBoundingClientRect().width);
  expect.ok(Math.abs(box - boxR) < 30, `hai ngăn bằng nhau ${box}/${boxR}`);

  step('Cuộn đồng bộ: cuộn tài liệu trái → phải cuộn cùng lượng; cuộn phải → trái theo');
  const sA = () => page.$eval(`${H} .writer-scroll`, (e) => e.scrollTop);
  const sB = () => frame.$eval('.writer-scroll', (e) => e.scrollTop);
  await frame.waitForFunction(() => document.querySelector('.writer-scroll').scrollHeight > 3000, null, { timeout: 10000 });
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .writer-scroll').scrollHeight > 3000);
  const a0 = await sA(), b0 = await sB();
  await page.$eval(`${H} .writer-scroll`, (e) => { e.scrollTop += 600; });
  await page.waitForTimeout(500);
  expect.ok(Math.abs((await sB()) - b0 - 600) < 4, `phải cuộn theo: ${b0} → ${await sB()}`);
  await frame.$eval('.writer-scroll', (e) => { e.scrollTop += 300; });
  await page.waitForTimeout(500);
  expect.ok(Math.abs((await sA()) - a0 - 900) < 4, `trái cuộn theo: ${a0} → ${await sA()}`);

  step('Tắt Cuộn đồng bộ → cuộn riêng từng bên');
  await page.click(btn('Cuộn đồng bộ'));
  const b1 = await sB();
  await page.$eval(`${H} .writer-scroll`, (e) => { e.scrollTop += 500; });
  await page.waitForTimeout(400);
  expect.equal(await sB(), b1);
  await page.click(btn('Cuộn đồng bộ'));

  step('Kéo đường chia đổi độ rộng → Đặt lại vị trí cửa sổ chia đều lại');
  const div = await page.$(`${H} .writer-sbs .sbs-div`);
  const r = await div.boundingBox();
  await page.mouse.move(r.x + 3, r.y + 200); await page.mouse.down(); await page.mouse.move(r.x - 200, r.y + 200, { steps: 5 }); await page.mouse.up();
  const w1 = await page.$eval(`${H} .writer-sbs`, (e) => parseFloat(e.style.width));
  expect.ok(w1 > 55, `ngăn phải rộng ra: ${w1}%`);
  await page.click(btn('Đặt lại vị trí cửa sổ'));
  expect.equal(await page.$eval(`${H} .writer-sbs`, (e) => e.style.width), '50%');

  step('Sửa ở ngăn phải → tab của tài liệu đó cập nhật');
  await frame.click('.body-ed p');
  await frame.evaluate(() => { const p = document.querySelector('.body-ed p'); const r = document.createRange(); r.selectNodeContents(p); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await page.keyboard.type('SỬA SONG SONG ');
  await page.waitForTimeout(300);
  await page.click(`${H} .body-ed p`); // rời ngăn phải
  await page.waitForTimeout(500);

  step('Tắt Xem song song (nút ✕ trên ngăn); ở tài liệu gốc bấm Xem song song → chỉ một tài liệu khác nên mở ngay');
  await page.click(`${H} .writer-sbs button[aria-label="Tắt Xem song song"]`);
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .writer-sbs'));
  expect.equal(await page.$eval(`${H} .writer-scroll`, (e) => e.style.marginRight), '');
  await page.click(`.doc-tab:has-text("${nameA}")`);
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent.includes('SỬA SONG SONG Bản A – dòng 1'), null, { timeout: 10000 });
  await tab('Xem');
  await page.click(btn('Xem song song'));
  await page.waitForSelector(`${H} .writer-sbs[aria-label="Xem song song: sbs-ban-b.docx"]`, { timeout: 5000 });
  expect.ok(!(await page.$(D)), 'không cần hộp chọn khi chỉ có một tài liệu khác');
  const f2 = await (await page.$(`${H} iframe.writer-sbs-pane`)).contentFrame();
  await f2.waitForFunction(() => document.querySelector('.body-ed')?.textContent.includes('Bản B – dòng 1'), null, { timeout: 15000 });
  await page.screenshot({ path: join(out, 'writer-sbs.png') });

  step('Đóng tài liệu kia → Xem song song tự tắt và báo');
  await page.click('.doc-tab:has-text("sbs-ban-b.docx") .dt-x');
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã tắt Xem song song')) || document.querySelector('.dlg button'), null, { timeout: 5000 });
  const ask = await page.$('.dlg button:has-text("Không lưu")');
  if (ask) { await ask.click(); await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã tắt Xem song song')), null, { timeout: 5000 }); }
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .writer-sbs'), null, { timeout: 5000 });
  expect.equal(await page.$eval(`${H} .writer-scroll`, (e) => e.style.marginRight), '');
};
