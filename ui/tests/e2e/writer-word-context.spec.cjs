/* Writer vận hành đủ ngữ cảnh như Word (góp ý chung 5–6 sau 1.0.2): phím tắt định dạng chữ/đoạn, Tăng/Giảm cỡ chữ,
   thụt lề theo điểm dừng tab 1,27 cm, thụt treo, giãn dòng, di chuyển đoạn, nâng/hạ cấp đề mục, F4 lặp lệnh,
   Hoàn tác/Làm lại mọi lệnh, Tìm và Thay thế (Thay tất cả, ký tự đại diện), Đi tới, ngăn Dẫn hướng Ctrl+F,
   chữ ẩn và gạch chân đôi/theo từ ghi DOCX và đọc lại. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a">Alpha beta gamma delta.</p><p id="b">Bravo charlie.</p><p id="c">Charlie delta echo.</p><h2 id="h">Đề mục hai</h2><p id="d">Cuối văn bản kappa lambda.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  /** chọn chữ trong đoạn theo chuỗi con (hoặc đặt con trỏ khi collapse) */
  const pick = (sel, sub, opts = {}) => page.evaluate(([sel, sub, o]) => {
    const p = document.querySelector(sel); p.closest('[contenteditable]').focus();
    const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let t, at = -1;
    while ((t = w.nextNode())) { at = t.data.indexOf(sub); if (at >= 0) break; }
    const r = document.createRange(); r.setStart(t, at + (o.caret ?? 0)); if (o.caret !== undefined) r.collapse(true); else r.setEnd(t, at + sub.length);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  }, [sel, sub, opts]);
  const spanOf = (sel, sub) => page.evaluate(([sel, sub]) => {
    const p = document.querySelector(sel);
    const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let t;
    while ((t = w.nextNode())) if (t.data.includes(sub)) break;
    const el = t.parentElement, cs = getComputedStyle(el);
    let ul = false, ulStyle = ''; for (let x = el; x && x !== p; x = x.parentElement) { const c = getComputedStyle(x); if (c.textDecorationLine.includes('underline')) { ul = true; ulStyle = c.textDecorationStyle; break; } }
    return { text: t.data, size: parseFloat(cs.fontSize) * 0.75, family: cs.fontFamily, tt: cs.textTransform, caps: cs.fontVariantCaps, ul, ulStyle, cls: el.className, hidden: !!el.closest('.hid'), display: cs.display };
  }, [sel, sub]);
  const css = (sel, prop) => page.$eval(sel, (e, p) => getComputedStyle(e)[p], prop);
  const near = (a, b, msg) => expect.ok(Math.abs(parseFloat(a) - b) < 0.6, `${msg}: ${a} ≠ ${b}`);
  const text = (sel) => page.$eval(sel, (e) => e.textContent);
  /** kết quả tìm đang tô (CSS Highlight 'find-cur') */
  const curHit = () => page.evaluate(() => { const h = CSS.highlights.get('find-cur'); return h ? [...h][0].toString() : ''; });

  step('Ctrl+Shift+> / Ctrl+Shift+< / Ctrl+] theo dãy cỡ của Word, giữ nguyên phông gốc');
  const base = await spanOf('#a', 'beta');
  await pick('#a', 'beta');
  await page.keyboard.press('ControlOrMeta+Shift+Period');
  let st = await spanOf('#a', 'beta');
  const GROW = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
  const up1 = GROW.find((x) => x > base.size + 0.01);
  near(st.size, up1, 'Tăng cỡ chữ');
  expect.equal(st.family, base.family, 'Tăng cỡ chữ không được đổi phông');
  expect.equal(await page.evaluate(() => getSelection().toString()), 'beta', 'vùng chọn giữ nguyên');
  await page.keyboard.press('ControlOrMeta+Shift+Period');
  near((await spanOf('#a', 'beta')).size, GROW.find((x) => x > up1), 'Tăng lần hai');
  await page.keyboard.press('ControlOrMeta+Shift+Comma');
  near((await spanOf('#a', 'beta')).size, up1, 'Giảm cỡ chữ');
  await page.keyboard.press('ControlOrMeta+BracketRight');
  near((await spanOf('#a', 'beta')).size, up1 + 1, 'Ctrl+] tăng 1 pt');
  expect.ok(await page.$('.ribbon button[title^="Tăng cỡ chữ"]'), 'thiếu nút Tăng cỡ chữ trên Ribbon');
  await page.click('.ribbon button[title^="Giảm cỡ chữ"]');
  near((await spanOf('#a', 'beta')).size, up1, 'nút Giảm cỡ chữ');

  step('Con trỏ trong từ: Ctrl+Shift+A cả từ thành chữ hoa, con trỏ giữ chỗ; bấm lại để bỏ');
  await pick('#a', 'gamma', { caret: 2 });
  await page.keyboard.press('ControlOrMeta+Shift+KeyA');
  st = await spanOf('#a', 'gamma');
  expect.equal(st.tt, 'uppercase');
  expect.equal(st.text, 'gamma', 'chỉ đúng một từ');
  expect.deepEqual(await page.evaluate(() => { const s = getSelection(); return [s.isCollapsed, s.anchorOffset]; }), [true, 2]);
  await page.keyboard.press('ControlOrMeta+Shift+KeyA');
  expect.equal((await spanOf('#a', 'gamma')).tt, 'none');

  step('Ctrl+Shift+K chữ hoa nhỏ, Ctrl+Shift+D gạch đôi, Ctrl+Shift+W gạch dưới từ (không đóng tài liệu), Ctrl+Shift+H ẩn chữ');
  await pick('#b', 'Bravo');
  await page.keyboard.press('ControlOrMeta+Shift+KeyK');
  expect.equal((await spanOf('#b', 'Bravo')).caps, 'small-caps');
  await pick('#c', 'Charlie');
  await page.keyboard.press('ControlOrMeta+Shift+KeyD');
  st = await spanOf('#c', 'Charlie');
  expect.ok(st.ul && st.ulStyle === 'double', 'chưa gạch chân đôi');
  const tabs0 = await page.locator('.doc-tabs .doc-tab, .doctabs .tab').count();
  await pick('#c', 'delta');
  await page.keyboard.press('ControlOrMeta+Shift+KeyW');
  expect.ok(await page.$('.body-ed'), 'Ctrl+Shift+W không được đóng tài liệu');
  expect.equal(await page.locator('.doc-tabs .doc-tab, .doctabs .tab').count(), tabs0);
  st = await spanOf('#c', 'delta');
  expect.ok(st.ul && st.cls.includes('ulw'), 'chưa gạch dưới từ');
  await pick('#d', 'kappa');
  await page.keyboard.press('ControlOrMeta+Shift+KeyH');
  st = await spanOf('#d', 'kappa');
  expect.ok(st.hidden && st.display === 'none', 'chữ ẩn phải biến mất');
  await page.keyboard.press('ControlOrMeta+Shift+Digit8');
  expect.ok(await page.$('.doc.show-marks'), 'Ctrl+Shift+8 (Ctrl+*) phải bật ký tự định dạng');
  expect.equal((await spanOf('#d', 'kappa')).display, 'inline', 'bật ¶ thì chữ ẩn hiện ra');
  await page.keyboard.press('ControlOrMeta+Shift+Digit8');

  step('Ctrl+Space bỏ định dạng ký tự');
  await pick('#a', 'beta');
  await page.keyboard.press('ControlOrMeta+Space');
  near((await spanOf('#a', 'beta')).size, base.size, 'cỡ chữ về theo đoạn');

  step('Ctrl+M / Ctrl+Shift+M thụt lề theo 1,27 cm; Ctrl+T thụt treo; Ctrl+Q bỏ định dạng đoạn');
  const cm = 96 / 2.54;
  await pick('#b', 'charlie', { caret: 1 });
  await page.keyboard.press('ControlOrMeta+KeyM');
  near(await css('#b', 'marginLeft'), 1.27 * cm, 'Ctrl+M');
  await page.keyboard.press('ControlOrMeta+KeyM');
  near(await css('#b', 'marginLeft'), 2.54 * cm, 'Ctrl+M lần hai');
  await page.keyboard.press('ControlOrMeta+Shift+KeyM');
  near(await css('#b', 'marginLeft'), 1.27 * cm, 'Ctrl+Shift+M');
  await page.click('.ribbon button[title^="Tăng thụt lề"]');
  near(await css('#b', 'marginLeft'), 2.54 * cm, 'nút Tăng thụt lề dời lề như Word (không tạo blockquote)');
  expect.equal(await page.$('.body-ed blockquote'), null);
  await page.keyboard.press('ControlOrMeta+KeyQ');
  near(await css('#b', 'marginLeft'), 0, 'Ctrl+Q');
  await pick('#c', 'echo', { caret: 1 });
  await page.keyboard.press('ControlOrMeta+KeyT');
  near(await css('#c', 'marginLeft'), 1.27 * cm, 'Ctrl+T lề trái');
  near(await css('#c', 'textIndent'), -1.27 * cm, 'Ctrl+T dòng đầu treo');
  await page.keyboard.press('ControlOrMeta+Shift+KeyT');
  near(await css('#c', 'marginLeft'), 0, 'Ctrl+Shift+T');
  near(await css('#c', 'textIndent'), 0, 'Ctrl+Shift+T dòng đầu');

  step('Ctrl+2 / Ctrl+5 / Ctrl+1 giãn dòng; menu Giãn dòng đánh dấu giá trị đang dùng và có Thêm/Bỏ khoảng cách');
  await page.keyboard.press('ControlOrMeta+Digit2');
  expect.ok((await page.$eval('#c', (e) => e.style.lineHeight)).includes('* 2'), 'Ctrl+2');
  await page.click('.ribbon button[title^="Giãn dòng"]');
  expect.equal((await page.locator('.pop-menu [aria-checked="true"], .pop-menu .checked').first().textContent()).trim().slice(0, 3), '2,0');
  expect.ok(await page.locator('.pop-menu').getByText('Thêm khoảng cách trước đoạn').count() + await page.locator('.pop-menu').getByText('Bỏ khoảng cách trước đoạn').count() === 1);
  await page.keyboard.press('Escape');
  await pick('#c', 'echo', { caret: 1 });
  await page.keyboard.press('ControlOrMeta+Digit5');
  expect.ok((await page.$eval('#c', (e) => e.style.lineHeight)).includes('* 1.5'), 'Ctrl+5');
  await page.keyboard.press('ControlOrMeta+Digit1');
  expect.ok((await page.$eval('#c', (e) => e.style.lineHeight)).includes('* 1)'), 'Ctrl+1');

  step('Alt+Shift+↓/↑ đổi chỗ đoạn; Alt+Shift+←/→ nâng/hạ cấp đề mục');
  await pick('#a', 'Alpha', { caret: 1 });
  await page.keyboard.press('Alt+Shift+ArrowDown');
  expect.deepEqual(await page.$$eval('.body-ed > *', (els) => els.map((e) => e.id).slice(0, 2)), ['b', 'a']);
  expect.equal(await page.evaluate(() => getSelection().anchorNode.parentElement.closest('p').id), 'a', 'con trỏ đi theo đoạn');
  await page.keyboard.press('Alt+Shift+ArrowUp');
  expect.deepEqual(await page.$$eval('.body-ed > *', (els) => els.map((e) => e.id).slice(0, 2)), ['a', 'b']);
  await pick('#h', 'mục', { caret: 1 });
  await page.keyboard.press('Alt+Shift+ArrowLeft');
  expect.equal(await page.evaluate(() => getSelection().anchorNode.parentElement.closest('h1,h2,h3,p').tagName), 'H1', 'nâng cấp thành Đề mục 1');
  await page.keyboard.press('Alt+Shift+ArrowRight');
  expect.equal(await page.evaluate(() => getSelection().anchorNode.parentElement.closest('h1,h2,h3,p').tagName), 'H2', 'hạ cấp về Đề mục 2');

  step('F4 lặp lại lệnh định dạng vừa dùng');
  await pick('#d', 'lambda');
  await page.keyboard.press('ControlOrMeta+Shift+KeyA');
  await pick('#d', 'Cuối');
  await page.keyboard.press('F4');
  expect.equal((await spanOf('#d', 'Cuối')).tt, 'uppercase', 'F4 chưa lặp lại Ctrl+Shift+A');

  step('Ký tự đặc biệt: Ctrl+Alt+C ©, Ctrl+Shift+Space dấu cách không ngắt');
  await pick('#d', 'văn', { caret: 0 });
  await page.keyboard.press('ControlOrMeta+Alt+KeyC');
  await page.keyboard.press('ControlOrMeta+Shift+Space');
  expect.ok((await text('#d')).includes('©\u00a0văn'), 'chưa chèn © và dấu cách không ngắt: ' + JSON.stringify(await text('#d')));

  step('Hoàn tác/Làm lại mọi lệnh: Ctrl+Z trả lại từng bước, Ctrl+Y làm lại');
  await pick('#b', 'Bravo', { caret: 0 });
  await page.keyboard.press('ControlOrMeta+KeyM');
  near(await css('#b', 'marginLeft'), 1.27 * cm, 'Ctrl+M');
  await page.keyboard.press('ControlOrMeta+KeyE');
  expect.equal(await css('#b', 'textAlign'), 'center');
  await page.keyboard.press('ControlOrMeta+KeyZ');
  expect.notEqual(await css('#b', 'textAlign'), 'center', 'Ctrl+Z bỏ căn giữa');
  near(await css('#b', 'marginLeft'), 1.27 * cm, 'Ctrl+Z lần một chỉ bỏ căn giữa');
  await page.keyboard.press('ControlOrMeta+KeyZ');
  near(await css('#b', 'marginLeft'), 0, 'Ctrl+Z lần hai bỏ thụt lề');
  await page.keyboard.press('ControlOrMeta+KeyY');
  near(await css('#b', 'marginLeft'), 1.27 * cm, 'Ctrl+Y làm lại thụt lề');
  await page.keyboard.press('ControlOrMeta+KeyY');
  expect.equal(await css('#b', 'textAlign'), 'center', 'Ctrl+Y làm lại căn giữa');
  await page.keyboard.press('ControlOrMeta+KeyZ'); await page.keyboard.press('ControlOrMeta+KeyZ');
  // gõ chữ: hoàn tác theo từng từ
  await pick('#d', '.', { caret: 1 });
  await page.keyboard.type(' một hai');
  await page.keyboard.press('ControlOrMeta+KeyZ');
  expect.ok((await text('#d')).replace(/\u00a0/g, ' ').endsWith('lambda. một '), 'Ctrl+Z sau khi gõ bỏ từ cuối: ' + await text('#d'));
  await page.keyboard.press('ControlOrMeta+KeyZ');
  expect.ok((await text('#d')).replace(/\u00a0/g, ' ').trimEnd().endsWith('lambda.'), 'Ctrl+Z lần hai bỏ hết phần gõ: ' + await text('#d'));
  expect.equal(await page.$eval('.qat button[title^="Hoàn tác"]', (b) => b.disabled), false);

  step('Ctrl+H: Thay thế – Thay tất cả (một bước Hoàn tác), Thay thế từng chỗ, ký tự đại diện');
  await pick('#a', 'Alpha', { caret: 0 });
  await page.keyboard.press('ControlOrMeta+KeyH');
  await page.waitForSelector('.dlg:has-text("Tìm và Thay thế")');
  expect.equal(await page.getAttribute('.dlg [role="tab"].on', 'class'), 'on');
  expect.equal((await page.textContent('.dlg [role="tab"].on')).trim(), 'Thay thế');
  await page.fill('.dlg label:has-text("Tìm") input', 'delta');
  await page.fill('.dlg label:has-text("Thay bằng") input', 'DELTA');
  await page.click('.dlg button:has-text("Thay tất cả")');
  expect.ok((await page.textContent('.fr-msg')).includes('Đã thay 2 chỗ'), await page.textContent('.fr-msg'));
  expect.ok((await text('#a')).includes('DELTA') && (await text('#c')).includes('DELTA'));
  // định dạng của chữ được giữ (delta trong #c đang gạch dưới từ)
  expect.ok((await spanOf('#c', 'DELTA')).ul, 'Thay thế phải giữ định dạng chữ');
  await page.click('.qat button[title^="Hoàn tác"]');
  expect.ok((await text('#a')).includes('delta') && (await text('#c')).includes('delta'), 'Hoàn tác (thanh truy cập nhanh) trả lại cả Thay tất cả');
  // Thêm >> : Phân biệt hoa/thường + Thay thế từng chỗ
  await page.click('.dlg button:has-text("Thêm >>")');
  await page.check('.dlg label:has-text("Phân biệt chữ hoa/thường") input');
  await page.fill('.dlg label:has-text("Tìm") input', 'Charlie');
  await page.fill('.dlg label:has-text("Thay bằng") input', 'Charles');
  await pick('#a', 'Alpha', { caret: 0 });
  await page.click('.dlg button:has-text("Tìm tiếp")');
  expect.equal(await curHit(), 'Charlie', 'Tìm tiếp tô đúng chữ (phân biệt hoa thường)');
  expect.ok((await page.textContent('.fr-msg')).includes('Kết quả 1/1'));
  await page.click('.dlg .dlg-foot button:text-is("Thay thế")');
  expect.ok((await text('#c')).startsWith('Charles'), 'Thay thế từng chỗ');
  expect.ok((await text('#b')).includes('charlie'), 'không thay chữ khác hoa/thường');
  await page.uncheck('.dlg label:has-text("Phân biệt chữ hoa/thường") input');
  await page.check('.dlg label:has-text("Dùng ký tự đại diện") input');
  await page.fill('.dlg label:has-text("Tìm") input', '(Bravo) (charlie)');
  await page.fill('.dlg label:has-text("Thay bằng") input', '\\2 \\1');
  await page.click('.dlg button:has-text("Thay tất cả")');
  expect.ok((await text('#b')).startsWith('charlie Bravo'), 'ký tự đại diện + \\1 \\2: ' + await text('#b'));
  await page.uncheck('.dlg label:has-text("Dùng ký tự đại diện") input');

  step('Ctrl+G / thẻ Đi tới: đề mục, trang; Đóng');
  await page.click('.dlg [role="tab"]:has-text("Đi tới")');
  await page.selectOption('.fr-goto select[size]', 'head');
  await page.fill('.fr-goto input', '1');
  await page.click('.dlg .dlg-foot button:has-text("Đi tới")');
  expect.equal(await page.evaluate(() => { const n = getSelection().anchorNode; return (n.nodeType === 1 ? n : n.parentElement).closest('h1,h2,h3')?.id; }), 'h', 'Đi tới đề mục 1');
  await page.selectOption('.fr-goto select[size]', 'page');
  await page.fill('.fr-goto input', '1');
  await page.click('.dlg .dlg-foot button:has-text("Đi tới")');
  expect.equal(await page.textContent('.fr-msg').catch(() => ''), '', 'Đi tới trang 1 không lỗi');
  await page.click('.dlg .dlg-foot button:has-text("Đóng")');
  await pick('#a', 'Alpha', { caret: 0 });
  await page.keyboard.press('ControlOrMeta+KeyG');
  await page.waitForSelector('.fr-goto');
  await page.click('.dlg .dlg-foot button:has-text("Đóng")');

  step('Ctrl+F: ngăn Dẫn hướng – ô tìm, đếm kết quả, Enter đi tới kết quả, thẻ Kết quả');
  await pick('#d', 'văn');
  await page.keyboard.press('ControlOrMeta+KeyF');
  await page.waitForTimeout(100);
  expect.equal(await page.evaluate(() => document.activeElement?.className), 'pane-search');
  expect.equal(await page.inputValue('.pane-search'), 'văn', 'lấy chữ đang chọn làm từ khóa');
  await page.fill('.pane-search', 'charl');
  expect.ok((await page.textContent('.nav-count')).includes('2'), await page.textContent('.nav-count'));
  expect.equal(await page.locator('.nav-res button').count(), 2);
  await page.keyboard.press('Enter');
  expect.equal((await curHit()).toLowerCase(), 'charl');
  expect.equal(await page.evaluate(() => document.activeElement?.className), 'pane-search', 'Enter giữ tiêu điểm ở ô tìm để Enter tiếp');
  await page.keyboard.press('Enter');
  expect.ok((await page.textContent('.nav-count')).includes('2/2'), await page.textContent('.nav-count'));
  await page.click('.nav-res button >> nth=1');
  expect.equal(await page.evaluate(() => getSelection().anchorNode.parentElement.closest('p').id), 'c');
  await page.keyboard.press('Escape');

  step('Lưu DOCX: chữ ẩn = w:vanish, gạch đôi = w:u double, gạch dưới từ = w:u words, chữ hoa nhỏ; mở lại vẫn đúng');
  await pick('#a', 'Alpha', { caret: 0 });
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'writer-word-context.docx'); await dl.saveAs(saved);
  const xml = execFileSync('python3', ['-I', '-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', saved]).toString();
  expect.ok(/<w:vanish\/>[\s\S]{0,400}kappa/.test(xml), 'thiếu w:vanish cho chữ ẩn');
  expect.ok(/<w:u w:val="double"\/>[\s\S]{0,200}Charles/.test(xml), 'thiếu gạch đôi');
  expect.ok(xml.includes('<w:u w:val="words"/>'), 'thiếu gạch dưới từ');
  expect.ok(xml.includes('<w:smallCaps/>'), 'thiếu chữ hoa nhỏ');
  await page.evaluate(() => document.querySelectorAll('.body-ed').forEach((e) => (e.dataset.old = '1')));
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.keyboard.press('ControlOrMeta+o')]);
  await chooser.setFiles(saved);
  await page.waitForFunction(() => [...document.querySelectorAll('.body-ed:not([data-old])')].some((e) => e.offsetParent && e.textContent.includes('Charles')));
  const re = await page.evaluate(() => {
    const ed = [...document.querySelectorAll('.body-ed:not([data-old])')].find((e) => e.offsetParent && e.textContent.includes('Charles'));
    const find = (sub) => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode())) if (t.data.includes(sub)) return t.parentElement; return null; };
    const ulOf = (el) => { for (let x = el; x && x !== ed; x = x.parentElement) { const c = getComputedStyle(x); if (c.textDecorationLine.includes('underline')) return c.textDecorationStyle + (x.closest('.ulw') ? '+words' : ''); } return ''; };
    return { hid: !!find('kappa')?.closest('.hid'), dbl: ulOf(find('Charles')), words: ulOf((() => { const w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode())) if (t.data === 'delta') return t.parentElement; return null; })()), sc: getComputedStyle(find('Bravo')).fontVariantCaps };
  });
  expect.ok(re.hid, 'mở lại: chữ ẩn');
  expect.equal(re.dbl, 'double', 'mở lại: gạch đôi');
  expect.ok(re.words.includes('words'), 'mở lại: gạch dưới từ ' + re.words);
  expect.equal(re.sc, 'small-caps', 'mở lại: chữ hoa nhỏ');
};
