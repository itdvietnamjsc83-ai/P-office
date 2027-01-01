/* L8 (P2): Phương trình như Word – Chèn › Phương trình (Alt+=) giữa chữ → Cùng dòng, đoạn trống → Hiển thị; ô sửa dạng tuyến tính
   (\pi → π, Tab sang ô ⬚ kế tiếp), tab ngữ cảnh Phương trình: Cấu trúc (Phân số, Căn…), Ký hiệu, Chuyên nghiệp/Tuyến tính,
   Hiển thị/Cùng dòng, Căn lề; menu chuột phải (Lưu làm phương trình mới, Xóa), phương trình có sẵn, Hoàn tác;
   lưu DOCX: m:oMath / m:oMathPara (m:jc), LibreOffice nhận thành đối tượng công thức. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    localStorage.removeItem('poffice.eqs');
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a">Diện tích hình tròn là</p><p id="b"><br></p><p id="z">Định lý:</p><p id="w"><br></p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  const inp = '.eq-editor input.eq-input';
  const tab = (t) => page.click(`nav.tabs button.tab:text-is("${t}")`);
  const rbBig = (l) => page.click(`.ribbon button:has(.rb-label:text-is("${l}"))`);
  const endOf = async (sel) => {
    await page.$eval(sel, (e) => e.scrollIntoView({ block: 'center' }));
    await page.$eval(sel, (e) => { const r = document.createRange(); r.selectNodeContents(e); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); e.closest('[contenteditable="true"]').focus(); });
  };
  const val = () => page.$eval(inp, (i) => i.value);
  const eqs = () => page.$$eval('.body-ed .eq', (l) => l.map((e) => ({ lin: e.dataset.lin, disp: e.classList.contains('disp'), jc: e.dataset.jc ?? '', on: e.classList.contains('eq-on'), view: e.dataset.view ?? '', par: e.parentElement.id })));

  step('Chèn › Phương trình ở cuối đoạn có chữ → phương trình Cùng dòng, ô sửa mở, tab ngữ cảnh "Phương trình"; gõ A=\\pi r^2 → A=πr^2');
  await endOf('#a');
  await page.keyboard.type(' ');
  await tab('Chèn');
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Phương trình")) > button:first-child');
  await page.waitForSelector(inp);
  expect.ok(await page.$eval('nav.tabs button.tab:text-is("Phương trình")', (b) => b.classList.contains('on') || b.getAttribute('aria-selected') === 'true'), 'tab Phương trình đang mở');
  await page.keyboard.type('A=\\pi r^2');
  expect.equal(await val(), 'A=πr^2', 'tự sửa \\pi + dấu cách → π');
  let l = await eqs();
  expect.deepEqual([l[0].lin, l[0].disp, l[0].par, l[0].on], ['A=πr^2', false, 'a', true]);
  expect.ok(await page.$eval('.body-ed .eq math msup', (m) => m.textContent === 'r2'), 'MathML có chỉ số trên');
  await page.keyboard.press('Enter');
  await page.waitForSelector(inp, { state: 'detached' });
  expect.equal((await eqs())[0].on, false);

  step('Đoạn trống + Alt+= → phương trình Hiển thị; Cấu trúc › Phân số đứng: ⬚/⬚ chọn ô đầu, gõ a, Tab, gõ b → a/b');
  await endOf('#b');
  await page.keyboard.press('Alt+Equal');
  await page.waitForSelector(inp);
  l = await eqs();
  expect.deepEqual([l[1].disp, l[1].par], [true, 'b'], 'đoạn trống → Hiển thị');
  await rbBig('Phân số');
  await page.click('.pop-menu button.pm-item:has(.pm-cap:text-is("Phân số đứng"))');
  expect.equal(await val(), '⬚/⬚');
  await page.keyboard.type('a');
  await page.keyboard.press('Tab');
  await page.keyboard.type('b');
  expect.equal(await val(), 'a/b');
  expect.ok(await page.$eval('#b .eq math mfrac', (m) => m.textContent === 'ab'), 'mfrac a/b');

  step('Ký hiệu ± (thư viện), gõ c; Cấu trúc › Căn › Căn bậc hai → √⬚, gõ x');
  await page.click('.gal-sym .gal-item[aria-label="±"]');
  await page.keyboard.type('c');
  await rbBig('Căn');
  await page.click('.pop-menu button.pm-item:has(.pm-cap:text-is("Căn bậc hai"))');
  await page.keyboard.type('x');
  expect.equal(await val(), 'a/b±c√x');
  expect.ok(await page.$eval('#b .eq math', (m) => !!m.querySelector('msqrt') && !!m.querySelector('mfrac')), 'có căn và phân số');

  step('Chuyển đổi: Tuyến tính → hiện một dòng chữ; Chuyên nghiệp → dựng lại; Đổi thành Cùng dòng / Hiển thị; Căn lề › Trái');
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Tuyến tính")) > button:first-child');
  await page.waitForSelector('#b .eq .eq-lin');
  expect.equal(await page.$eval('#b .eq .eq-lin', (e) => e.textContent), 'a/b±c√x');
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Chuyên nghiệp")) > button:first-child');
  await page.waitForSelector('#b .eq math');
  await page.click('.ribbon button:has(.rb-label:text-is("Đổi thành Cùng dòng"))');
  expect.equal((await eqs())[1].disp, false);
  await page.click('.ribbon button:has(.rb-label:text-is("Đổi thành Hiển thị"))');
  expect.equal((await eqs())[1].disp, true);
  await page.click('.ribbon button:has(.rb-label:text-is("Căn lề"))');
  await page.click('.pop-menu button.pm-item:has-text("Trái")');
  expect.equal((await eqs())[1].jc, 'left');
  expect.equal(await page.$eval('#b .eq', (e) => getComputedStyle(e).textAlign), 'left');
  await page.keyboard.press('Escape');
  await page.waitForSelector(inp, { state: 'detached' });

  step('Bấm vào phương trình → mở lại để sửa; chuột phải › Lưu làm phương trình mới… → có trong Chèn › Phương trình › Phương trình của tôi');
  await page.click('#a .eq');
  await page.waitForSelector(inp);
  expect.equal(await val(), 'A=πr^2');
  await page.keyboard.press('Escape');
  await page.click('#b .eq', { button: 'right' });
  await page.click('.pop-menu button:has-text("Lưu làm phương trình mới")');
  await page.fill('input[aria-label="Tên phương trình"]', 'Phân số của tôi');
  await page.click('.dlg button.primary:text-is("OK")');
  expect.ok((await page.evaluate(() => localStorage.getItem('poffice.eqs'))).includes('Phân số của tôi'));

  step('Chèn › Phương trình ▾ › Định lý Pythagore ở cuối "Định lý:" → Cùng dòng a^2+b^2=c^2; "Phương trình của tôi" hiện mục đã lưu');
  await endOf('#z');
  await page.keyboard.type(' ');
  await tab('Chèn');
  await page.click('.ribbon .rb-split:has(.rb-label:text-is("Phương trình")) .rb-caret');
  expect.ok(await page.isVisible('.pop-menu .pm-head:text-is("Phương trình của tôi")'));
  expect.ok(await page.isVisible('.pop-menu .pm-cap:text-is("Phân số của tôi")'));
  await page.click('.pop-menu button.pm-item:has(.pm-cap:text-is("Định lý Pythagore"))');
  await page.waitForSelector(inp);
  expect.equal(await val(), 'a^2+b^2=c^2');
  await page.keyboard.press('Escape');
  l = await eqs();
  expect.deepEqual(l.map((x) => [x.par, x.disp]), [['a', false], ['b', true], ['z', false]]);

  step('Alt+= rồi Backspace khi ô trống → gỡ phương trình trống (như Word); chuột phải › Xóa phương trình, Ctrl+Z khôi phục');
  await endOf('#w');
  await page.keyboard.press('Alt+Equal');
  await page.waitForSelector(inp);
  await page.waitForFunction((s) => document.activeElement === document.querySelector(s), inp);
  expect.equal((await eqs()).length, 4);
  await page.keyboard.press('Backspace');
  await page.waitForSelector(inp, { state: 'detached' });
  expect.equal((await eqs()).length, 3);
  await page.click('#z .eq', { button: 'right' });
  await page.click('.pop-menu button:has-text("Xóa phương trình")');
  expect.equal((await eqs()).length, 2);
  await page.click('#a');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed .eq').length === 3);

  step('Lưu DOCX → 3 m:oMath, 1 m:oMathPara căn trái, m:f + m:rad; python-docx mở được; LibreOffice nhận 3 đối tượng công thức');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'equation.docx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile, re, docx
x = zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode()
docx.Document(sys.argv[1])
print(json.dumps({'om': len(re.findall('<m:oMath>', x)), 'para': len(re.findall('<m:oMathPara>', x)), 'jc': 'm:jc m:val="left"' in x, 'f': '<m:f>' in x, 'rad': '<m:rad>' in x, 'pi': 'π' in x}))`, p]).toString());
  expect.deepEqual(info, { om: 3, para: 1, jc: true, f: true, rad: true, pi: true });
  execFileSync('soffice', ['--headless', '--convert-to', 'odt', '--outdir', out, p], { stdio: 'ignore', timeout: 120000 });
  const n = execFileSync('python3', ['-I', '-c', `
import sys, zipfile
z = zipfile.ZipFile(sys.argv[1]); print(sum(1 for n in z.namelist() if n.startswith('Object') and n.endswith('content.xml') and b'<math' in z.read(n)))`, join(out, 'equation.odt')]).toString().trim();
  expect.equal(n, '3', 'LibreOffice: 3 đối tượng công thức');
  await page.$eval('#b', (e) => e.scrollIntoView({ block: 'center' }));
  await page.screenshot({ path: join(out, 'writer-equation.png') });
};
