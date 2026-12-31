/* 31/12/2026 – Khung cho kiểu: đoạn dùng kiểu nằm trong khung có bề rộng, vị trí riêng, chữ chạy quanh; lưu DOCX (w:framePr), mở lại; khung tính từ lề trang; bỏ khung. */
const { join } = require('node:path'), { readFileSync } = require('node:fs'), JSZip = require('jszip'), W = require('./lib/wedit.cjs');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(8000); const H = '.doc-host:not([hidden])', f = join(out, 'khung.docx'), ED = `${H} .body-ed`;
  execFileSync('python3', ['-c', `
import docx,sys
d=docx.Document()
t='Dự án đầu tư hệ thống thông tin phục vụ công tác quản lý điều hành của đơn vị, gồm phần mềm, thiết bị và đào tạo. '
d.add_paragraph('Mở đầu tài liệu. '+t*3); d.add_paragraph('Lưu ý quan trọng cho người đọc'); d.add_paragraph('Dòng lưu ý thứ hai')
for i in range(14): d.add_paragraph('Đoạn %d. '%i+t*4)
d.save(sys.argv[1])`, f]);
  await W.openDocx(page, baseURL, f, /Đoạn 13/);
  const P = (t) => page.locator(`${ED} > p`).filter({ hasText: t }).first();
  const rc = (t) => P(t).evaluate((e) => { const r = e.getBoundingClientRect(), o = e.parentElement.getBoundingClientRect(); return { x: r.x - o.x, y: r.y - o.y, w: r.width, h: r.height, ow: o.width, b: r.bottom - o.y }; });
  const pages = () => page.$eval(`${H} .statusbar, .statusbar`, (e) => +/\/ (\d+)/.exec(e.textContent)?.[1]).catch(() => 0);
  const line1 = (t) => P(t).evaluate((e) => { const r = document.createRange(); r.setStart(e.firstChild, 0); r.setEnd(e.firstChild, 5); const a = r.getBoundingClientRect(), o = e.parentElement.getBoundingClientRect(); return { x: a.x - o.x, y: a.y - o.y }; });
  const near = (a, b, m, d = 2) => expect.ok(Math.abs(a - b) <= d, `${m}: ${a} ≠ ${b}`), sel = (l) => page.locator('.frm-dlg .field').filter({ hasText: l }).locator('select, input'), cm = 37.795;
  const save = async (n) => { const g = await W.saveDocx(page, join(out, n)); return [g, await (await JSZip.loadAsync(readFileSync(g))).file('word/styles.xml').async('string')]; };
  const edit = async () => { await P('Lưu ý quan trọng').click(); await page.locator('.rb-gallery .gal-item').filter({ hasText: 'Lưu ý' }).first().click({ button: 'right' }); await page.locator('.pop-menu button').filter({ hasText: /^Sửa/ }).first().click(); await page.waitForSelector('.sd'); await page.click('.sd-tabs button:has-text("Khác")'); await page.click('.sd button:has-text("Khung…")'); await page.waitForSelector('.frm-dlg'); };
  const done = async () => { await page.waitForSelector('.frm-dlg', { state: 'detached' }); await page.click('.dlg-foot button:has-text("Đồng ý")'); await page.waitForSelector('.sd', { state: 'detached' }); await page.waitForTimeout(700); };

  step('Kiểu mới có khung 5 cm, bên phải, chữ chạy quanh');
  await P('Lưu ý quan trọng').click(); await page.click('.ribbon button:has-text("Kiểu mới")'); await page.waitForSelector('.sd');
  await page.locator('.sd label.sd-f:has-text("Tên kiểu") input').fill('Lưu ý'); await page.click('.sd-tabs button:has-text("Khác")'); await page.click('.sd button:has-text("Khung…")'); await page.waitForSelector('.frm-dlg');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '1.png' });
  await sel('Vị trí').first().selectOption('right'); await sel('Cao tối thiểu').fill('2'); await page.click('.dlg-foot button:text-is("OK")'); await done();
  await P('Dòng lưu ý thứ hai').click(); await page.locator('.rb-gallery .gal-item').filter({ hasText: 'Lưu ý' }).first().click(); await page.waitForTimeout(700);
  let a = await rc('Lưu ý quan trọng'), b = await rc('Dòng lưu ý thứ hai'); near(a.w, 5 * cm, 'rộng 5 cm'); near(a.x + a.w, a.ow, 'sát lề phải'); near(a.h, 2 * cm, 'cao tối thiểu 2 cm');
  near(b.x, a.x, 'đoạn cùng kiểu xếp trong cùng khung'); expect.ok(b.y >= a.b - 1, 'đoạn hai nằm dưới đoạn một');
  let l = await line1('Đoạn 0.'); expect.ok(l.y < a.b && l.x < 5, 'chữ chạy ngay cạnh khung ' + JSON.stringify([l, a]));
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '2.png' });

  step('Lưu, mở lại: khung còn trong kiểu, hiện như cũ; LibreOffice mở được');
  let [g, x] = await save('khung1.docx'); let m = /<w:framePr[^>]*>/.exec(x); expect.ok(m && /w:w="283[45]"/.test(m[0]) && /w:xAlign="right"/.test(m[0]) && /w:hRule="atLeast"/.test(m[0]) && /w:wrap="around"/.test(m[0]), String(m));
  expect.ok(W.loPages(g, out) >= 1);
  await W.openDocx(page, baseURL, g, /Đoạn 13/); const c = await rc('Lưu ý quan trọng'); near(c.w, a.w, 'mở lại rộng'); near(c.x, a.x, 'mở lại vị trí'); near(c.y, a.y, 'mở lại dọc');

  step('Vị trí dọc tính từ lề trang: khung ở cuối trang một, chữ lấp phía trên; phóng to không đổi chỗ');
  await edit(); await sel('Vị trí').nth(1).selectOption('bottom'); expect.equal(await sel('So với').nth(1).inputValue(), 'margin'); await page.click('.dlg-foot button:text-is("OK")'); await done();
  a = await rc('Lưu ý quan trọng'); const mg = await page.evaluate((h) => { const e = document.querySelector(h + ' [data-margins]'), t = JSON.parse(e.dataset.margins); return { t: t.t[0], b: t.b[0], H: document.querySelector(h + ' .page, ' + h + ' .pg')?.offsetHeight ?? 0 }; }, H);
  expect.ok(a.y > 500 && Math.abs(a.b - (1056 - mg.t - mg.b)) < 3, 'khung cuối trang một ' + JSON.stringify([a, mg])); l = await line1('Đoạn 0.'); expect.ok(l.y < 300, 'chữ lấp phía trên khung ' + l.y);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '3.png' });
  [g, x] = await save('khung2.docx'); expect.ok(/<w:framePr[^>]*w:vAnchor="margin"[^>]*w:yAlign="bottom"/.test(x), 'ghi vị trí theo lề'); expect.ok(!/--fy|data-fry/.test(x));

  step('Bỏ khung: đoạn về bình thường, tệp không còn framePr');
  await edit(); await page.click('.dlg-foot button:text-is("Bỏ khung")'); await done(); a = await rc('Lưu ý quan trọng'); near(a.w, a.ow, 'rộng hết cột'); expect.equal(await page.locator(`${ED} [data-fry]`).count(), 0);
  [, x] = await save('khung3.docx'); expect.ok(!/<w:framePr/.test(x), 'hết framePr');
};
