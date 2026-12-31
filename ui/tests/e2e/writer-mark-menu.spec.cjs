/* W171 (góp ý 10:36 31/12/2026): bấm vào số, ký tự đầu dòng thì tô đậm số đó và các số cùng cấp; chuột phải lên số hiện lệnh của chính số:
   đổi cấp, kiểu số, ký tự, màu, đậm nghiêng, áp cho mọi mục cùng cấp hoặc chỉ một mục, sau số là gì, bỏ số. Đủ ba loại: danh sách,
   đoạn đánh số theo kiểu, đề mục. Lưu DOCX, mở lại giữ nguyên; Hoàn tác trả về đúng. */
const { join } = require('path');
const { execFileSync } = require('child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  page.setDefaultTimeout(6000);
  const H = '.doc-host:not([hidden])';
  const errs = []; page.on('pageerror', (e) => errs.push(e.message));
  /** chuột phải (hoặc bấm trái) lên số/dấu của khối thứ i theo bộ chọn */
  const at = async (sel, i, button = 'right') => {
    const l = page.locator(`${H} .body-ed ${sel}`).nth(i); await l.scrollIntoViewIfNeeded(); await page.waitForTimeout(80);
    const p = await l.evaluate((el) => { const w = document.createTreeWalker(el, 4), t = w.nextNode(), r = document.createRange(), c = getComputedStyle(el, '::before'); r.setStart(t, 0); r.setEnd(t, 1); const q = r.getClientRects()[0]; return el.tagName === 'LI' && !el.dataset.wi ? { x: el.getBoundingClientRect().left + parseFloat(c.left) + 4, y: q.top + q.height / 2 } : { x: q.left - (parseFloat(c.width) || 14) - (parseFloat(c.marginRight) || 0) + 3, y: q.top + q.height / 2 }; });
    await page.mouse.click(p.x, p.y, { button }); await page.waitForTimeout(120);
  };
  const item = (t) => page.locator('.pop-menu').last().locator('[role="menuitem"]').filter({ hasText: t }).first();
  const cmd = async (a, b) => {
    await page.locator('.pop-menu').first().locator('[role="menuitem"]').filter({ hasText: a }).first().click(); await page.waitForTimeout(160);
    if (b) { await page.locator('.pop-menu').last().locator(`[role="menuitem"]`).filter({ hasText: new RegExp('^\\s*' + b.replace(/[.()+]/g, '\\$&')) }).first().click(); }
    await W.settle(page, 350);
  };
  const close = async () => { while (await page.locator('.pop-menu').count()) { await page.keyboard.press('Escape'); await page.waitForTimeout(60); } };
  const head = () => page.locator('.pop-menu .pm-head').first().innerText();
  const hl = () => page.$$eval(`${H} .mk-hl i`, (x) => x.map((e) => (e.className ? 'M' : 'o')).join(''));
  const marks = (sel) => page.$$eval(`${H} .body-ed ${sel}`, (x) => x.map((e) => e.parentElement.tagName + (e.parentElement.dataset.bu || e.parentElement.dataset.nf || '') + (e.parentElement.getAttribute('start') || '') + ':' + e.firstChild.textContent.trim()).join(' '));

  step('Danh sách 5 mục đánh số: bấm trái vào số → tô đậm số đó, xám nhạt các số cùng cấp; gõ chữ thì hết tô');
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(400);
  await page.click(`${H} .body-ed`);
  await page.keyboard.type('z');
  await page.evaluate(() => { const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'); ed.innerHTML = '<ol data-nf="n1"><li>mot</li><li>hai</li><li>ba</li><li>bon</li><li>nam</li></ol><p>cuoi</p>'; });
  await page.locator(`${H} .body-ed ol li`).nth(4).click(); await page.keyboard.type(' '); await W.settle(page);
  await at('ol li', 1, 'left'); expect.equal(await hl(), 'oMooo', 'số bấm đậm hơn, bốn số còn lại nhạt');
  await page.keyboard.press('Tab'); await W.settle(page);
  expect.equal(await page.$$eval(`${H} .body-ed ol ol > li`, (x) => x.map((e) => e.textContent).join()), 'hai', 'Tab ngay sau khi bấm số: xuống cấp 2');
  await page.keyboard.press('Shift+Tab'); await W.settle(page);
  expect.equal(await page.locator(`${H} .body-ed ol ol`).count(), 0, 'Shift+Tab: về cấp 1');
  await page.keyboard.press('End'); await page.keyboard.type('x'); expect.equal(await hl(), '', 'gõ chữ: hết tô'); await page.keyboard.press('Backspace'); await W.settle(page);

  step('Chuột phải số 2: đầu menu ghi Số thứ tự · Cấp 1; đổi kiểu a) cho cả cấp; Hoàn tác về 1.; làm lại');
  await at('ol li', 1); expect.match(await head(), /^số thứ tự · cấp 1$/i); expect.equal(await page.locator('.pop-menu [role="menuitem"]:has-text("Cắt")').count(), 0, 'không lẫn lệnh khác');
  await cmd('Đổi kiểu số', 'a)'); expect.equal(await marks('li'), 'OLn5:mot OLn5:hai OLn5:ba OLn5:bon OLn5:nam');
  await page.keyboard.press('Control+z'); await W.settle(page); expect.match(await marks('li'), /^OLn1:mot/); await page.keyboard.press('Control+y'); await W.settle(page);

  step('Chỉ mục này: đổi mục ba thành ✓, mục sau vẫn là d), e)');
  await at('ol li', 2); await cmd('Áp dụng cho', 'Chỉ mục này'); expect.equal(await hl(), 'M', 'chỉ tô số đang chọn');
  await cmd('Đổi thành ký tự', '✓'); expect.equal(await marks('li'), 'OLn5:mot OLn5:hai UL✓:ba OLn54:bon OLn54:nam');
  const gaps = await page.$$eval(`${H} .body-ed li`, (x) => x.slice(1).map((e, i) => Math.round(e.getBoundingClientRect().top - x[i].getBoundingClientRect().top)));
  expect.ok(Math.max(...gaps) - Math.min(...gaps) <= 2, 'dòng không hở thêm: ' + gaps);

  step('Màu đỏ và đậm cho mọi số cùng cấp: chữ trong mục giữ nguyên; Chuyển tới cấp 2');
  await at('ol li', 0); await page.click('.pm-bar button[aria-label="Đậm"]'); await W.settle(page); expect.equal(await page.locator('.pm-bar button[aria-pressed="true"]').count(), 1, 'nút Đậm đang bật, menu còn mở');
  await page.locator('.pop-menu').first().locator('[role="menuitem"]').filter({ hasText: 'Màu' }).first().click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[title*="#FF0000"]').first().click(); await W.settle(page);
  const look = (sel) => page.$$eval(`${H} .body-ed ${sel}`, (x) => x.map((e) => { const c = getComputedStyle(e, '::before'); return c.fontWeight + c.color + '|' + getComputedStyle(e).fontWeight; }).join(' '));
  expect.equal(await look('ol:first-of-type li'), '700rgb(255, 0, 0)|400 700rgb(255, 0, 0)|400');
  await close(); await at('ol li', 1); await cmd('Chuyển tới cấp', 'Cấp 2'); expect.equal(await page.locator(`${H} .body-ed ol ol li`).count(), 1); await at('ol ol li', 0); expect.match(await head(), /cấp 2/i); await cmd('Lên cấp 1'); expect.equal(await page.locator(`${H} .body-ed ol ol li`).count(), 0);

  step('Sau số là dấu cách; bỏ số của một mục → đoạn thường');
  await at('ol li', 0); await cmd('Sau số là', 'Dấu cách');
  const gap = await page.locator(`${H} .body-ed ol li`).first().evaluate((e) => parseFloat(e.style.getPropertyValue('--nh'))); expect.ok(gap > 8 && gap < 24, 'chữ sát sau số: ' + gap);
  await at('ol li', 3); await cmd('Bỏ số của mục này'); expect.equal(await page.$$eval(`${H} .body-ed > p`, (x) => x.map((e) => e.textContent.trim()).filter(Boolean).slice(0, 1).join()), 'nam');

  step('Lưu DOCX, mở lại: kiểu số, ký tự, màu, đậm còn đủ');
  const f = join(out, 'mark-menu.docx'), before = await page.$$eval(`${H} .body-ed li`, (x) => x.map((e) => getComputedStyle(e, '::before').color + getComputedStyle(e, '::before').fontWeight + e.textContent.trim()).join('/'));
  await W.saveDocx(page, f); await W.openDocx(page, baseURL, f, /mot/);
  expect.equal(await page.$$eval(`${H} .body-ed li`, (x) => x.map((e) => getComputedStyle(e, '::before').color + getComputedStyle(e, '::before').fontWeight + e.textContent.trim()).join('/')), before);
  expect.match(await marks('li'), /^OL\S+:mot OL\S+:hai UL✓:ba OL\S+4:bon$/);
  expect.match(execFileSync('unzip', ['-p', f, 'word/numbering.xml']).toString(), /<w:suff w:val="space"\/>/);
  await at('ol li', 1); expect.match(await head(), /số thứ tự · cấp 1/i); await cmd('Đổi kiểu số', 'I.'); expect.match(await page.locator(`${H} .body-ed ol li`).nth(1).evaluate((e) => getComputedStyle(e, '::before').content), /upper-roman/, 'danh sách của tệp cũng đổi được');

  step('Đề mục đánh số: đổi I. ở cấp 1 → cả mục lục số; Xuống cấp 2; bỏ số của một đề mục');
  await page.evaluate(() => { const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'); ed.innerHTML = '<h1>Alpha</h1><h2>Beta</h2><h1>Gamma</h1><h1>Delta</h1><p>het</p>'; });
  await page.locator(`${H} .body-ed p`).last().click(); await page.keyboard.type('y');
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`); await page.click(`${H} .ribbon button[title^="Danh sách nhiều cấp"]`); await page.click('.pop-menu button:has-text("1. – 1.1. – 1.1.1.")'); await W.settle(page, 500);
  const hn = () => page.$$eval(`${H} .body-ed :is(h1,h2,h3)`, (x) => x.map((e) => `${e.tagName[1]}${e.dataset.hn ?? '-'}${e.textContent}`).join(' '));
  expect.equal(await hn(), '11.Alpha 21.1.Beta 12.Gamma 13.Delta');
  await at('h1', 1); expect.match(await head(), /số đề mục · cấp 1/i); expect.equal(await hl(), 'oMo'); await cmd('Đổi kiểu số', 'I.'); expect.equal(await hn(), '1I.Alpha 2I.1.Beta 1II.Gamma 1III.Delta');
  await at('h1', 1); await cmd('Xuống cấp 2'); expect.equal(await hn(), '1I.Alpha 2I.1.Beta 2I.2.Gamma 1II.Delta');
  await at('h2', 0); await cmd('Bỏ số của mục này'); expect.equal(await hn(), '1I.Alpha 2-Beta 2I.1.Gamma 1II.Delta');
  await at('h1', 0); await cmd('Sau số là', 'Không có gì');
  const f2 = join(out, 'mark-menu-2.docx'); await W.saveDocx(page, f2); await W.openDocx(page, baseURL, f2, /Alpha/); expect.equal(await hn(), '1I.Alpha 2-Beta 2I.1.Gamma 1II.Delta', 'mở lại giữ nguyên');
  expect.equal(await page.locator(`${H} .body-ed h1`).first().evaluate((e) => getComputedStyle(e, '::before').content), '"I."', 'sau số không có gì');

  step('Đoạn đánh số theo kiểu của tệp Word: đổi kiểu số cả cấp, một mục xuống cấp, bỏ số một mục; lưu mở lại giữ nguyên');
  await W.openDocx(page, baseURL, join(fixtures, 'style-num-list.docx'), /xin chào/);
  const K3 = '[data-ps="Kieu3"]', sns = () => page.$$eval(`${H} .body-ed ${K3}`, (e) => e.filter((x) => x.textContent).map((x) => (x.dataset.nonum ? '-' : x.dataset.sn) + x.textContent[0]).join(' '));
  await at(K3, 1); expect.match(await head(), /số thứ tự · cấp 1/i); await cmd('Đổi kiểu số', '1)'); expect.equal(await sns(), '1)a 2)b 3)c 4)d 5)e 6)f 7)g 8)h');
  await at(K3, 1); await cmd('Xuống cấp 2'); expect.match(await sns(), /^1\)a a\.b 2\)c/); await at(K3, 3); await cmd('Bỏ số của mục này'); expect.match(await sns(), /^1\)a a\.b 2\)c -d 3\)e/);
  await at(K3, 4); await cmd('Đánh lại từ đầu'); expect.match(await sns(), /-d 1\)e 2\)f/);
  const s3 = await sns(), f3 = join(out, 'mark-menu-3.docx'); await W.saveDocx(page, f3); await W.openDocx(page, baseURL, f3, /xin chào/); expect.equal(await sns(), s3);
  expect.equal(errs.join('; '), '');
};
