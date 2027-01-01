/* Kịch bản soạn thảo 3 (W23): lưu ngay tệp Word thể thức hành chính → định dạng từng đoạn giữ y như tệp gốc (đối chiếu bằng
   python-docx theo định dạng thật đã tính kế thừa, và số trang LibreOffice dựng – thay cho mở trên Word); định dạng ký tự/đoạn
   bằng phím tắt Word; giãn dòng; chuỗi thao tác rồi Hoàn tác từng bước về đúng trạng thái trước đó và Làm lại về đúng trạng thái
   sau; lưu → mở lại giữ nguyên định dạng và số trang. Sau mỗi bước kiểm bất biến trang (không tràn lề, không khoảng trắng lạ). */
const { join } = require('node:path');
const { mkdirSync } = require('node:fs');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, ctx, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'edit-format.docx');
  const lo = join(out, 'lo-edit'); mkdirSync(lo, { recursive: true });
  const py0 = W.pySig(f);

  step('Mở tệp gốc rồi lưu ngay (Ctrl+S) → mọi đoạn giữ đúng định dạng thật, thiết lập trang, bảng; LibreOffice dựng cùng số trang');
  await W.openDocx(page, baseURL, f);
  let r = await W.check(page, expect, 'mở tệp', { caret: false });
  const p0 = r.pages;
  const sig0 = await W.docSig(page);
  await W.caretAt(page, /^Nhiệm vụ 1:/, 'start');
  const saved0 = await W.saveDocx(page, join(out, 'edit-format-saved0.docx'));
  const py1 = W.pySig(saved0);
  expect.deepEqual(W.cmpPySig(py0, py1), [], 'định dạng sau khi lưu khác tệp gốc');
  expect.deepEqual(py1.tables.map((t) => [t.rows, t.cols]), py0.tables.map((t) => [t.rows, t.cols]), 'bảng giữ số hàng/cột');
  expect.equal(py1.sections[0].hdr.replace(/\d+/g, '#'), py0.sections[0].hdr.replace(/\d+/g, '#'), 'đầu trang (số trang) giữ nguyên');
  const loA = W.loPages(f, lo), loB = W.loPages(saved0, lo);
  expect.equal(loB, loA, `LibreOffice: tệp gốc ${loA} trang, tệp lưu lại ${loB} trang`);

  step('Định dạng ký tự bằng phím tắt Word: Ctrl+B/I/U, Ctrl+] tăng cỡ, Ctrl+Shift+> lên cỡ kế tiếp');
  const selWords = async (re, words) => page.evaluate(({ src, words }) => {
    const b = [...document.querySelectorAll('.body-ed > p')].find((x) => new RegExp(src).test(x.textContent));
    b.scrollIntoView({ block: 'center' });
    const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let n; while ((n = tw.nextNode()) && !n.data.includes(words));
    const i = n.data.indexOf(words); const rg = document.createRange(); rg.setStart(n, i); rg.setEnd(n, i + words.length);
    const s = getSelection(); s.removeAllRanges(); s.addRange(rg);
  }, { src: re.source, words });
  const runFmt = (re, words) => page.evaluate(({ src, words }) => {
    const b = [...document.querySelectorAll('.body-ed > p')].find((x) => new RegExp(src).test(x.textContent));
    const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let n; while ((n = tw.nextNode()) && !n.data.includes(words.split(' ')[0]));
    const cs = getComputedStyle(n.parentElement);
    return { b: +cs.fontWeight >= 600, i: cs.fontStyle === 'italic', u: !!n.parentElement.closest('u') || /underline/.test(cs.textDecorationLine), pt: Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2 };
  }, { src: re.source, words });
  await selWords(/^Nhiệm vụ 1:/, 'phần mềm soạn thảo');
  await page.keyboard.press('ControlOrMeta+b'); await page.keyboard.press('ControlOrMeta+i'); await page.keyboard.press('ControlOrMeta+u');
  await W.check(page, expect, 'đậm/nghiêng/gạch chân', { caret: false });
  expect.deepEqual(await runFmt(/^Nhiệm vụ 1:/, 'phần mềm soạn thảo'), { b: true, i: true, u: true, pt: 14 });
  await page.keyboard.press('ControlOrMeta+]'); await page.keyboard.press('ControlOrMeta+]');
  expect.equal((await runFmt(/^Nhiệm vụ 1:/, 'phần mềm soạn thảo')).pt, 16, 'Ctrl+] hai lần: 14 → 16');
  await page.keyboard.press('ControlOrMeta+Shift+Period');
  expect.equal((await runFmt(/^Nhiệm vụ 1:/, 'phần mềm soạn thảo')).pt, 18, 'Ctrl+Shift+> : 16 → 18');
  await W.check(page, expect, 'đổi cỡ chữ', { caret: false });

  step('Định dạng đoạn: Ctrl+E/R/L/J căn lề, Ctrl+M / Ctrl+Shift+M thụt trái');
  const paraFmt = (re) => page.evaluate((src) => { const b = [...document.querySelectorAll('.body-ed > p')].find((x) => new RegExp(src).test(x.textContent)); const cs = getComputedStyle(b); return { align: cs.textAlign, ml: Math.round(parseFloat(cs.marginLeft)), lh: Math.round(parseFloat(cs.lineHeight) * 10) / 10 }; }, re.source);
  await W.caretAt(page, /^Nhiệm vụ 2:/, 10);
  const pf2 = await paraFmt(/^Nhiệm vụ 2:/);
  for (const [k, a] of [['e', 'center'], ['r', 'right'], ['l', 'left'], ['j', 'justify']]) {
    await page.keyboard.press('ControlOrMeta+' + k);
    expect.equal((await paraFmt(/^Nhiệm vụ 2:/)).align, a, `Ctrl+${k.toUpperCase()}`);
  }
  await page.keyboard.press('ControlOrMeta+m');
  expect.equal((await paraFmt(/^Nhiệm vụ 2:/)).ml, 48, 'Ctrl+M thụt trái 1,27 cm');
  await W.check(page, expect, 'thụt trái');
  await page.keyboard.press('ControlOrMeta+Shift+m');
  expect.equal((await paraFmt(/^Nhiệm vụ 2:/)).ml, pf2.ml, 'Ctrl+Shift+M bỏ thụt');

  step('Giãn dòng Ctrl+2 (gấp đôi), Ctrl+5 (1,5 dòng) → chia trang lại đúng; Hoàn tác về giãn dòng gốc');
  await W.caretAt(page, /^Nhiệm vụ 3:/, 10);
  const pf3 = await paraFmt(/^Nhiệm vụ 3:/);
  await page.keyboard.press('ControlOrMeta+2');
  r = await W.check(page, expect, 'giãn dòng gấp đôi');
  const lh2 = (await paraFmt(/^Nhiệm vụ 3:/)).lh;
  expect.ok(Math.abs(lh2 / pf3.lh - 2 / 1.15) < 0.05, `giãn dòng gấp đôi: ${pf3.lh} → ${lh2}`);
  await page.keyboard.press('ControlOrMeta+5');
  const lh15 = (await paraFmt(/^Nhiệm vụ 3:/)).lh;
  expect.ok(Math.abs(lh15 / pf3.lh - 1.5 / 1.15) < 0.05, `giãn 1,5 dòng: ${lh15}`);
  await page.keyboard.press('ControlOrMeta+z'); await page.keyboard.press('ControlOrMeta+z');
  await W.check(page, expect, 'hoàn tác giãn dòng', { caret: false });
  expect.equal((await paraFmt(/^Nhiệm vụ 3:/)).lh, pf3.lh, 'giãn dòng về như cũ');

  step('Chuỗi thao tác (gõ, Enter, in đậm cả đoạn, căn giữa, gộp đoạn) → Hoàn tác từng bước về đúng trạng thái trước, Làm lại về đúng trạng thái sau');
  const states = [await W.docSig(page)];
  const J = (x) => JSON.stringify(x);
  const acts = [
    async () => { await W.caretAt(page, /^Nhiệm vụ 4:/, 'end'); await page.keyboard.type(' Hoàn thành trong quý I.'); },
    async () => { await page.keyboard.press('Enter'); await page.keyboard.type('Đoạn mới thêm sau Nhiệm vụ 4.'); },
    async () => { await page.evaluate(() => { const b = [...document.querySelectorAll('.body-ed > p')].find((x) => /^Nhiệm vụ 5:/.test(x.textContent)); const rg = document.createRange(); rg.selectNodeContents(b); const s = getSelection(); s.removeAllRanges(); s.addRange(rg); }); await page.keyboard.press('ControlOrMeta+b'); },
    async () => { await W.caretAt(page, /^Nhiệm vụ 6:/, 5); await page.keyboard.press('ControlOrMeta+e'); },
    async () => { await W.caretAt(page, /^Nhiệm vụ 7:/, 'end'); await page.keyboard.press('Delete'); },
  ];
  for (const a of acts) { await a(); await page.waitForTimeout(1100); await W.settle(page); states.push(await W.docSig(page)); }
  for (let k = 1; k < states.length; k++) expect.notEqual(J(states[k]), J(states[k - 1]), `thao tác ${k} có thay đổi tài liệu`);
  const walk = async (key, from, to, dir) => {
    for (let k = from; k !== to; k += dir) {
      const want = J(states[k + dir]); let ok = false;
      let cur;
      // như Word: gõ chữ hoàn tác theo từng từ → một thao tác có thể cần nhiều lần bấm, nhưng phải đi qua đúng trạng thái đích
      for (let n = 0; n < 15 && !ok; n++) { await page.keyboard.press(key); await W.settle(page, 150); cur = await W.docSig(page); ok = J(cur) === want; }
      const dd = ok ? [] : states[k + dir].map((b, i) => (J(b) === J(cur[i]) ? null : { i, can: b, dang: cur[i] })).filter(Boolean).slice(0, 2);
      expect.ok(ok, `${key === 'ControlOrMeta+z' ? 'Hoàn tác' : 'Làm lại'} không về đúng trạng thái ${k + dir}: ${J(dd)} (khối ${cur?.length} / ${states[k + dir].length})`);
      await W.check(page, expect, `${key} bước ${k + dir}`, { caret: false });
    }
  };
  await page.mouse.click(5, 400); // bấm ra ngoài trang: chốt cụm gõ
  await page.evaluate(() => document.querySelector('.body-ed').focus());
  await walk('ControlOrMeta+z', states.length - 1, 0, -1);
  r = await W.inv(page);
  await walk('ControlOrMeta+y', 0, states.length - 1, 1);

  step('Lưu (Ctrl+S) → mở lại tệp vừa lưu: nội dung, định dạng hiển thị, số trang y như trước khi lưu; các đoạn không sửa giữ đúng định dạng gốc');
  const sigSave = await W.docSig(page);
  const pagesSave = (await W.inv(page)).pages;
  const saved1 = await W.saveDocx(page, join(out, 'edit-format-saved1.docx'));
  const changed = /^(Nhiệm vụ [1-8]:|Đoạn mới thêm)/; // Nhiệm vụ 8 đã gộp vào 7 (Delete cuối đoạn 7)
  expect.deepEqual(W.cmpPySig(py0, W.pySig(saved1), (t) => changed.test(t)), [], 'đoạn không sửa bị đổi định dạng');
  // lần lưu thứ hai trên cùng tài liệu: đầu/chân trang không sửa vẫn giữ nguyên phần gốc của Word (không dựng lại kiểu P.Office)
  const z1 = await require('jszip').loadAsync(require('node:fs').readFileSync(saved1));
  expect.deepEqual(Object.keys(z1.files).filter((k) => /header_po|footer_po/.test(k)), [], 'đầu/chân trang gốc bị dựng lại khi lưu lần hai');
  expect.ok(!!z1.file('word/header1.xml'), 'còn phần đầu trang gốc header1.xml');
  const page2 = await ctx.newPage();
  await W.openDocx(page2, baseURL, saved1);
  r = await W.check(page2, expect, 'mở lại tệp đã lưu', { caret: false });
  expect.equal(r.pages, pagesSave, 'số trang như trước khi lưu');
  const sigOpen = await W.docSig(page2);
  const diff = sigSave.map((b, i) => (J(b) === J(sigOpen[i]) ? null : { i, truoc: b, sau: sigOpen[i] })).filter(Boolean);
  expect.deepEqual(diff.slice(0, 3), [], `khác sau khi mở lại (${diff.length} khối)`);
  expect.equal(sigOpen.length, sigSave.length, 'số khối');
  await page2.screenshot({ path: join(out, 'writer-edit-reopen.png') });
  await page2.close();
  expect.ok(sig0.length > 30 && p0 >= 3, 'tệp mẫu đủ dài');
};
