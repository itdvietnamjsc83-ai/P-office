/* Kịch bản soạn thảo 2 (W23): sao chép/dán trong tài liệu, dán từ Word (HTML có định dạng), dán chữ thường nhiều dòng,
   cắt – dán chuyển đoạn, kéo thả chữ, gõ trong bảng, Tab sang ô/thêm hàng, bảng dài nhiều trang tự sang trang theo hàng
   như Word, dán khối lớn rồi hoàn tác. Sau mỗi bước kiểm chữ không tràn lề, không khoảng trắng lạ, con trỏ trong khung nhìn. */
const { join } = require('node:path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, ctx, baseURL, expect, step, out }) => {
  await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }).catch(() => undefined); // WebKit: không có quyền này, clipboard dùng được sẵn
  const f = W.makeAdminDoc(out, 'edit-paste.docx');
  await W.openDocx(page, baseURL, f);
  let r = await W.check(page, expect, 'mở tệp', { caret: false });
  const p0 = r.pages;
  const paras = (re) => page.evaluate((src) => [...document.querySelectorAll('.body-ed > p')].filter((x) => new RegExp(src).test(x.textContent)).map((b) => {
    const cs = getComputedStyle(b); const t = document.createTreeWalker(b, NodeFilter.SHOW_TEXT).nextNode();
    return { text: b.textContent.replace(/\s+/g, ' ').trim(), align: cs.textAlign, indent: Math.round(parseFloat(cs.textIndent)), fs: cs.fontSize, ff: cs.fontFamily.split(',')[0].replace(/"/g, ''), firstBold: t ? +getComputedStyle(t.parentElement).fontWeight >= 600 : null, html: b.outerHTML };
  }), re.source);
  const selectPara = (re) => page.evaluate((src) => { const b = [...document.querySelectorAll('.body-ed > p')].find((x) => new RegExp(src).test(x.textContent)); b.scrollIntoView({ block: 'center' }); const rg = document.createRange(); rg.selectNodeContents(b); const s = getSelection(); s.removeAllRanges(); s.addRange(rg); }, re.source);
  const junk = () => page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    return { mso: [...ed.querySelectorAll('[style]')].filter((e) => /mso-/i.test(e.getAttribute('style'))).length, msoClass: ed.querySelectorAll('[class*="Mso"]').length, oP: ed.getElementsByTagName('o:p').length, comments: [...ed.childNodes].filter((n) => n.nodeType === 8).length };
  });

  step('Sao chép một đoạn (Ctrl+C) rồi dán (Ctrl+V) sau đoạn khác → đoạn dán giữ chữ đậm, căn đều, thụt dòng đầu');
  const src2 = (await paras(/^Nhiệm vụ 2:/))[0];
  await selectPara(/^Nhiệm vụ 2:/);
  await page.keyboard.press('ControlOrMeta+c');
  await W.caretAt(page, /^Nhiệm vụ 9:/, 'end');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+v');
  r = await W.check(page, expect, 'dán đoạn trong tài liệu');
  let ps = await paras(/^Nhiệm vụ 2:/);
  expect.equal(ps.length, 2, 'có hai đoạn Nhiệm vụ 2');
  expect.deepEqual([ps[1].text, ps[1].align, ps[1].indent, ps[1].fs, ps[1].firstBold], [src2.text, src2.align, src2.indent, src2.fs, true], 'đoạn dán giống đoạn gốc');
  expect.ok(!/data-push|pg-gap/.test(ps[1].html), 'đoạn dán không mang dấu chia trang: ' + ps[1].html.slice(0, 160));

  step('Dán nội dung chép từ Word (HTML có định dạng) → giữ đậm/nghiêng/căn đều, bỏ mã rác của Word (MsoNormal, mso-…, o:p)');
  const wordHtml = '<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><!--StartFragment-->'
    + '<p class=MsoNormal style="margin-top:6.0pt;text-align:justify;text-indent:1.0cm;line-height:115%"><b><span style="font-size:14.0pt;line-height:115%;font-family:&quot;Times New Roman&quot;,serif;mso-fareast-font-family:Calibri">Dán từ Word 1:</span></b><span style="font-size:14.0pt;line-height:115%;font-family:&quot;Times New Roman&quot;,serif"> nội dung đoạn một <i>có chữ nghiêng</i>.<o:p></o:p></span></p>'
    + '<p class=MsoNormal style="text-align:justify;text-indent:1.0cm"><span style="font-size:14.0pt;font-family:&quot;Times New Roman&quot;,serif;mso-bidi-font-family:Arial">Dán từ Word 2: đoạn thứ hai.<o:p></o:p></span></p>'
    + '<p class=MsoNormal style="text-align:justify;text-indent:1.0cm"><span style="font-size:14.0pt;font-family:&quot;Times New Roman&quot;,serif">Dán từ Word 3: đoạn thứ ba.<o:p></o:p></span></p>'
    + '<!--EndFragment--></body></html>';
  await page.evaluate(async (h) => { await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([h], { type: 'text/html' }), 'text/plain': new Blob(['Dán từ Word 1: nội dung đoạn một có chữ nghiêng.\nDán từ Word 2: đoạn thứ hai.\nDán từ Word 3: đoạn thứ ba.'], { type: 'text/plain' }) })]); }, wordHtml);
  await W.caretAt(page, /^Nhiệm vụ 10:/, 'end');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+v');
  r = await W.check(page, expect, 'dán từ Word');
  ps = await paras(/^Dán từ Word \d/);
  expect.equal(ps.length, 3, 'ba đoạn riêng: ' + JSON.stringify(ps.map((x) => x.text)));
  expect.equal(ps[0].firstBold, true, 'chữ đậm giữ nguyên');
  expect.ok(ps.every((x) => x.align === 'justify'), 'căn đều giữ nguyên');
  expect.ok(/<(i|em)\b|font-style:\s*italic/.test(ps[0].html), 'chữ nghiêng giữ nguyên');
  expect.deepEqual(await junk(), { mso: 0, msoClass: 0, oP: 0, comments: 0 }, 'không còn mã rác của Word');

  step('Dán chữ thường nhiều dòng → mỗi dòng một đoạn, theo định dạng đoạn tại chỗ dán (như Word “Chỉ giữ chữ”)');
  await page.evaluate(async () => { await navigator.clipboard.writeText('Dòng chữ thường thứ nhất\nDòng chữ thường thứ hai\nDòng chữ thường thứ ba'); });
  await W.caretAt(page, /^Nhiệm vụ 11:/, 'end');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+v');
  await W.check(page, expect, 'dán chữ thường');
  ps = await paras(/^Dòng chữ thường thứ/);
  expect.equal(ps.length, 3, 'ba đoạn riêng: ' + JSON.stringify(ps.map((x) => x.html.slice(0, 80))));
  const dst = (await paras(/^Nhiệm vụ 11:/))[0];
  expect.ok(ps.every((x) => x.align === dst.align && x.indent === dst.indent && x.fs === dst.fs), 'theo định dạng đoạn tại chỗ dán');

  step('Bấm ba lần chọn cả đoạn “Nhiệm vụ 12”, cắt (Ctrl+X) rồi dán trước “Nhiệm vụ 3” → đoạn chuyển chỗ, không mất định dạng, không để lại đoạn trống');
  const nBefore = await page.$$eval('.body-ed > p', (e) => e.length);
  await page.evaluate(() => [...document.querySelectorAll('.body-ed > p')].find((x) => /^Nhiệm vụ 12:/.test(x.textContent)).scrollIntoView({ block: 'center' }));
  const box12 = await page.evaluate(() => { const b = [...document.querySelectorAll('.body-ed > p')].find((x) => /^Nhiệm vụ 12:/.test(x.textContent)); const t = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); t.nextNode(); const n = t.nextNode(); const rg = document.createRange(); rg.setStart(n, 5); rg.setEnd(n, 6); const r = rg.getBoundingClientRect(); return { x: r.left + 1, y: r.top + r.height / 2 }; });
  await page.mouse.click(box12.x, box12.y, { clickCount: 3 });
  await page.keyboard.press('ControlOrMeta+x');
  expect.equal(await page.$$eval('.body-ed > p', (e) => e.length), nBefore - 1, 'cắt cả đoạn, không để lại đoạn trống');
  await W.check(page, expect, 'cắt đoạn', { caret: false });
  expect.equal((await paras(/^Nhiệm vụ 12:/)).length, 0, 'đoạn đã cắt');
  await W.caretAt(page, /^Nhiệm vụ 3:/, 'start');
  await page.keyboard.press('ControlOrMeta+v');
  await W.check(page, expect, 'dán đoạn đã cắt');
  const order = await page.evaluate(() => [...document.querySelectorAll('.body-ed > p')].map((p) => (/^Nhiệm vụ (\d+):/.exec(p.textContent) || [])[1]).filter(Boolean).slice(0, 5));
  expect.deepEqual(order.slice(0, 4), ['1', '2', '12', '3'], 'thứ tự đoạn');
  const c12 = (await paras(/^Nhiệm vụ 12:/))[0];
  expect.deepEqual([c12.align, c12.indent, c12.firstBold], [src2.align, src2.indent, true]);

  // Playwright trên WebKit không phát được thao tác kéo thả chữ gốc của hệ điều hành → kịch bản này chỉ chạy trên Chromium
  if (page.context().browser()?.browserType().name() === 'webkit') step('Kéo thả cụm từ: bỏ qua trên WebKit (Playwright không giả lập được kéo chữ gốc)');
  else {
  step('Kéo thả một cụm từ đã bôi đen sang đoạn khác');
  const pts = await page.evaluate(() => {
    const ps = [...document.querySelectorAll('.body-ed > p')];
    const a = ps.find((x) => /^Nhiệm vụ 5:/.test(x.textContent)); const b = ps.find((x) => /^Nhiệm vụ 6:/.test(x.textContent));
    a.scrollIntoView({ block: 'center' });
    const tw = document.createTreeWalker(a, NodeFilter.SHOW_TEXT); let n; while ((n = tw.nextNode()) && !n.data.includes('bảng tính'));
    const i = n.data.indexOf('bảng tính'); const rg = document.createRange(); rg.setStart(n, i); rg.setEnd(n, i + 'bảng tính'.length);
    const s = getSelection(); s.removeAllRanges(); s.addRange(rg);
    const r1 = rg.getBoundingClientRect();
    const tb = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let m, last; while ((m = tb.nextNode())) last = m;
    const r2r = document.createRange(); r2r.setStart(last, last.data.length - 1); r2r.setEnd(last, last.data.length); const r2 = r2r.getBoundingClientRect();
    return { x1: r1.left + r1.width / 2, y1: r1.top + r1.height / 2, x2: r2.right + 1, y2: r2.top + r2.height / 2 };
  });
  await page.mouse.move(pts.x1, pts.y1); await page.mouse.down();
  await page.mouse.move(pts.x1 + 10, pts.y1 + 5, { steps: 3 });
  await page.mouse.move(pts.x2, pts.y2, { steps: 8 });
  await page.mouse.up();
  await W.check(page, expect, 'kéo thả chữ', { caret: false });
  const t5 = (await paras(/^Nhiệm vụ 5:/))[0].text, t6 = (await paras(/^Nhiệm vụ 6:/))[0].text;
  expect.ok(!/văn bản, bảng tính và/.test(t5) && /bảng tính\s*$/.test(t6), `cụm từ đã chuyển: …${t5.slice(40, 90)} | …${t6.slice(-40)}`);
  }

  step('Gõ trong ô bảng số liệu; Tab sang ô kế tiếp (chọn cả nội dung ô như Word)');
  await W.caretAt(page, /^Phòng 3$/, 'end');
  await page.keyboard.type(' – tầng 2');
  await W.check(page, expect, 'gõ trong ô');
  await page.keyboard.press('Tab');
  expect.equal(await page.evaluate(() => getSelection().toString().replace(/\n+$/, '')), '12', 'Tab chọn nội dung ô kế tiếp');

  step('Tab ở ô cuối thêm hàng mới; thêm 40 hàng → bảng dài hơn một trang tự sang trang theo hàng (không hàng nào lấn lề, vắt khe trang)');
  await W.caretAt(page, /^Phòng 6$/, 'end');
  await page.keyboard.press('Tab'); await page.keyboard.press('Tab');
  for (let i = 0; i < 40; i++) {
    await page.keyboard.press('Tab');
    await page.keyboard.type(String(7 + i));
    await page.keyboard.press('Tab');
    await page.keyboard.type(`Phòng ${7 + i}`);
    await page.keyboard.press('Tab'); await page.keyboard.press('Tab');
  }
  r = await W.check(page, expect, 'bảng dài', { wait: 600 });
  const tbl = await page.evaluate(() => {
    const t = [...document.querySelectorAll('.body-ed table')].find((x) => /Phòng 46/.test(x.textContent));
    const S = [...document.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect());
    const rows = [...t.rows].filter((x) => !x.classList.contains('pg-gap'));
    const pages = new Set(rows.map((x) => { const rc = x.getBoundingClientRect(); return S.findIndex((s) => rc.top >= s.top && rc.bottom <= s.bottom); }));
    return { rows: rows.length, pages: [...pages], gaps: t.querySelectorAll('tr.pg-gap').length };
  });
  expect.equal(tbl.rows, 47, 'đủ 47 hàng');
  expect.ok(!tbl.pages.includes(-1), 'mọi hàng nằm trọn trong một trang');
  expect.ok(tbl.pages.length >= 2 && tbl.gaps >= 1, `bảng trải trên ${tbl.pages.length} trang`);
  await page.screenshot({ path: join(out, 'writer-edit-table.png') });

  step('Gõ thêm chữ vào ô giữa bảng dài → các hàng sau dồn đúng, vẫn không lấn lề');
  await W.caretAt(page, /^Phòng 20$/, 'end');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Ghi chú thêm một dòng trong ô');
  await W.check(page, expect, 'thêm dòng trong ô bảng dài');

  step('Dán khối lớn (10 đoạn) ba lần → thêm trang, không tràn; Hoàn tác ba lần → số trang như trước');
  const before = (await W.inv(page)).pages;
  await page.evaluate(() => {
    const ps = [...document.querySelectorAll('.body-ed > p')];
    const a = ps.find((x) => /^Nhiệm vụ 13:/.test(x.textContent)); const b = ps.find((x) => /^Nhiệm vụ 20:/.test(x.textContent));
    const rg = document.createRange(); rg.setStartBefore(a.firstChild); rg.setEndAfter(b.lastChild);
    const s = getSelection(); s.removeAllRanges(); s.addRange(rg);
  });
  await page.keyboard.press('ControlOrMeta+c');
  await W.caretAt(page, /^Nhiệm vụ 24:/, 'end');
  await page.keyboard.press('Enter');
  for (let i = 0; i < 3; i++) { await page.keyboard.press('ControlOrMeta+v'); await W.settle(page, 250); }
  r = await W.check(page, expect, 'dán khối lớn', { wait: 700 });
  expect.ok(r.pages >= before + 2, `thêm trang (${before} → ${r.pages})`);
  for (let i = 0; i < 3; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 250); }
  r = await W.check(page, expect, 'hoàn tác dán', { wait: 700, caret: false });
  expect.equal(r.pages, before, 'số trang về như trước khi dán');
  expect.ok(r.pages >= p0, 'tài liệu không mất trang');
};
