/* Chép hình vẽ qua lại Slide → Writer → Sheet → Writer: vẫn là hình (không thành ảnh), giữ cỡ, tô, bóng, chữ; nhóm hình giữ nhóm; lưu DOCX được. */
const { join } = require('node:path'), W = require('./lib/wedit.cjs'), JSZip = require('jszip'), { readFileSync } = require('node:fs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(8000); await page.context().grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin });
  await page.setViewportSize({ width: 1500, height: 860 }); const H = '.doc-host:not([hidden]) ', st = H + '.slide-stage .slide', tick = (n = 250) => page.waitForTimeout(n), S = H + '.body-ed .wsh', P = H + '.sh-pic.shp';
  const go = async (a, sel) => { await page.goto('about:blank'); await page.goto(baseURL + '#' + a); await page.waitForSelector(H + sel); };
  const tab = (t) => page.locator(`${H}.tabs button:text-is("${t}")`).first().click(), rb = async (l) => { await page.locator(`${H}.ribbon button`, { hasText: l }).first().click(); await tick(150); }, it = (l) => page.locator('.pop-menu .pm-item:visible', { hasText: l }).last();
  const shot = async (n) => { if (process.env.SHOT) await page.screenshot({ path: `${process.env.SHOT}-${n}.png` }); };
  const doc = join(out, 'carry0.docx'); require('node:child_process').execFileSync('python3', ['-c', `import docx,sys
d=docx.Document(); d.add_heading('Mục mở đầu',1)
for i in range(9): d.add_paragraph('Đoạn %d của tài liệu'%i)
d.save(sys.argv[1])`, doc]);
  const near = (a, b, m) => expect.ok(Math.abs(a - b) < 1.5, `${m}: ${a} ≠ ${b}`);

  step('Slide: hình lục giác có chữ, bóng, tô chuyển màu; và nhóm hai hình → dán vào Writer');
  await go('slide', '.slide-stage .slide'); await page.click(H + '.slide-stage', { position: { x: 5, y: 5 } }); await page.keyboard.press('Control+m'); await tick();
  await tab('Chèn'); await rb('Hình khối'); await page.click('.pm-item[title="Lục giác"]'); await page.keyboard.press('Enter'); await tick(); await tab('Định dạng hình'); await rb('Tô chuyển màu'); await it('Tối dần').click(); await rb('Bóng đổ'); await it('Phía dưới').click(); await rb('Thêm, sửa chữ'); await page.keyboard.type('Khối A'); await page.keyboard.press('Escape'); await tick();
  const px = await page.locator(st + ' > .sl-shape').first().evaluate((e) => [e.offsetWidth * 4 / 3, e.offsetHeight * 4 / 3]); await page.keyboard.press('Control+c'); await tick(400);
  await W.openDocx(page, baseURL, doc, /Đoạn 8/); await W.caretAt(page, /^Mục mở đầu/, 'end'); await page.keyboard.press('Control+v'); await page.waitForSelector(S); await tick(400); await shot(1);
  const w = await page.locator(S).first().evaluate((e) => ({ ...JSON.parse(e.dataset.ws), text: e.textContent.trim(), fs: getComputedStyle(e.querySelector('.wsh-tx span span, .wsh-tx [data-b]')).fontSize })); near(w.w, px[0], 'rộng'); near(w.h, px[1], 'cao'); expect.equal(w.prst, 'hexagon'); expect.equal(w.fill.kind, 'grad'); expect.match(w.sh, /drop-shadow/); expect.equal(w.text, 'Khối A'); expect.equal(await page.locator(H + '.body-ed img').count(), 0); expect.ok(!/Khối A/.test(await page.locator(H + '.navpane, ' + H + '.nav-pane, ' + H + 'aside').first().innerText()), 'chữ trong hình lẫn vào ngăn Dẫn hướng');

  step('Writer: chèn thêm hình, nhóm lại; chép nhóm sang Sheet');
  await W.caretAt(page, /^Đoạn 6/, 'end'); await tab('Chèn'); await rb('Hình khối'); await page.click('.pm-item[title="Sao 5 cánh"]'); await page.keyboard.press('Enter'); await tick(400);
  const b = await page.locator(S).nth(0).boundingBox(), c = await page.locator(S).nth(1).boundingBox(), hex = await page.locator(S).nth(0).evaluate((e) => /hexagon/.test(e.dataset.ws)) ? b : c; await page.keyboard.down('Shift'); await page.mouse.click(hex.x + hex.width - 14, hex.y + hex.height / 2); await page.keyboard.up('Shift'); await tick(); await tab('Định dạng hình'); await rb('Nhóm hình'); await it('Nhóm các ảnh').click(); await tick(300); expect.equal(await page.locator(H + '.obj-group .wsh').count(), 2);
  const g = await page.locator(H + '.obj-group').evaluate((e) => [parseFloat(e.style.width), parseFloat(e.style.height)]); { const q = await page.locator(H + '.obj-group .wsh').first().boundingBox(); await page.mouse.click(q.x + q.width / 2, q.y + 10, { button: 'right' }); } await it('Sao chép').click(); await tick(500);
  const f = await W.saveDocx(page, join(out, 'carry.docx')); expect.match(await (await JSZip.loadAsync(readFileSync(f))).file('word/document.xml').async('string'), /<wpg:wgp[\s\S]*star5|<wpg:wgp[\s\S]*hexagon/);
  await go('sheet', '.cells td'); await page.click(H + 'td[data-a="C4"]'); await page.keyboard.press('Control+v'); await page.waitForSelector(P); await tick(400); await shot(2);
  expect.equal(await page.locator(P).count(), 1); const s = await page.locator(P).evaluate((e) => [e.offsetWidth, e.offsetHeight, e.textContent.trim(), e.querySelectorAll('.sl-kid').length]); near(s[0], g[0], 'rộng nhóm'); near(s[1], g[1], 'cao nhóm'); expect.equal(s[2], 'Khối A'); expect.equal(s[3], 2);

  step('Sheet → Writer: nhóm vẫn là nhóm, Bỏ nhóm được');
  await page.locator(P).click(); await page.keyboard.press('Control+c'); await tick(600); await W.openDocx(page, baseURL, doc, /Đoạn 8/); await W.caretAt(page, /^Đoạn 2/, 'end'); await page.keyboard.press('Control+v'); await page.waitForSelector(H + '.obj-group .wsh'); await tick(400); await shot(3);
  expect.equal(await page.locator(H + '.obj-group .wsh').count(), 2); expect.equal((await page.locator(H + '.obj-group').innerText()).trim(), 'Khối A'); await tab('Định dạng hình'); await rb('Nhóm hình'); await it('Bỏ nhóm').click(); await tick(300); expect.equal(await page.locator(H + '.obj-group').count(), 0); expect.equal(await page.locator(S).count(), 2);
};
