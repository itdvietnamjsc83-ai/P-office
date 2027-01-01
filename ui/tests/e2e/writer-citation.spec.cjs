/* L8 (P2): Trích dẫn và Tài liệu tham khảo như Word – Tham chiếu › Chèn trích dẫn ▾ (Thêm nguồn mới, Thêm chỗ giữ chỗ),
   menu chuột phải trích dẫn (Sửa trích dẫn: trang; Sửa nguồn), Tài liệu tham khảo ▾ (danh mục tự cập nhật), Kiểu (APA → IEEE
   đổi cả trích dẫn và danh mục), Quản lý nguồn (Danh sách chính / hiện tại, ✓ đã trích); lưu DOCX: customXml b:Sources,
   w:citation + CITATION, khối Bibliographies; LibreOffice hiện đúng chữ. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    localStorage.removeItem('poffice.bib.master');
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a">Kinh tế số phát triển nhanh</p><p id="b">Chuyển đổi số là xu hướng</p><p id="c"><br></p><p id="z">Hết.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  const tab = (t) => page.click(`nav.tabs button.tab:text-is("${t}")`);
  const endOf = async (sel) => {
    await page.$eval(sel, (e) => e.scrollIntoView({ block: 'center' }));
    await page.$eval(sel, (e) => { const r = document.createRange(); r.selectNodeContents(e); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); e.closest('[contenteditable="true"]').focus(); });
  };
  const cites = () => page.$$eval('.body-ed .fld.cite', (l) => l.map((e) => e.textContent));

  step('Tham chiếu › Chèn trích dẫn ▾ › Thêm nguồn mới…: Sách, 2 tác giả → thẻ Ngu20, trích dẫn (Nguyễn & Trần, 2020) ở cuối đoạn');
  await endOf('#a');
  await page.keyboard.type(' ');
  await tab('Tham chiếu');
  await page.click('.ribbon button:has(.rb-label:text-is("Chèn trích dẫn"))');
  await page.click('.pop-menu button:has-text("Thêm nguồn mới")');
  await page.waitForSelector('input[aria-label="Tác giả"]');
  await page.fill('input[aria-label="Tác giả"]', 'Nguyễn, Văn An; Trần, Thị Bình');
  await page.fill('input[aria-label="Tiêu đề"]', 'Kinh tế số Việt Nam');
  await page.fill('input[aria-label="Năm"]', '2020');
  await page.fill('input[aria-label="Thành phố"]', 'Hà Nội');
  await page.fill('input[aria-label="Nhà xuất bản"]', 'NXB Chính trị quốc gia');
  expect.equal(await page.inputValue('input[aria-label="Tên thẻ"]'), 'Ngu20');
  await page.click('.dlg button.primary:text-is("OK")');
  await page.waitForSelector('.body-ed #a .fld.cite');
  expect.deepEqual(await cites(), ['(Nguyễn & Trần, 2020)']);

  step('Chèn trích dẫn ▾ › Thêm chỗ giữ chỗ mới… (ChoGiuCho1) ở đoạn 2; chuột phải › Sửa nguồn… điền bài báo → (Lê, 2021)');
  await endOf('#b');
  await page.keyboard.type(' ');
  await page.click('.ribbon button:has(.rb-label:text-is("Chèn trích dẫn"))');
  expect.ok(await page.isVisible('.pop-menu button:has-text("Kinh tế số Việt Nam")'), 'nguồn đã tạo có trong menu');
  await page.click('.pop-menu button:has-text("Thêm chỗ giữ chỗ mới")');
  expect.equal(await page.inputValue('input[aria-label="Tên chỗ giữ chỗ"]'), 'ChoGiuCho1');
  await page.click('.dlg button.primary:text-is("OK")');
  await page.waitForSelector('.body-ed #b .fld.cite');
  expect.deepEqual(await cites(), ['(Nguyễn & Trần, 2020)', '(ChoGiuCho1)']);
  await page.click('#b .fld.cite', { button: 'right' });
  await page.click('.pop-menu button:has-text("Sửa nguồn")');
  await page.selectOption('select[aria-label="Loại nguồn"]', 'JournalArticle');
  await page.fill('input[aria-label="Tác giả"]', 'Lê, Minh');
  await page.fill('input[aria-label="Tiêu đề"]', 'Chuyển đổi số trong cơ quan nhà nước');
  await page.fill('input[aria-label="Tên tạp chí"]', 'Tạp chí Quản lý nhà nước');
  await page.fill('input[aria-label="Năm"]', '2021');
  await page.fill('input[aria-label="Trang"]', '10-25');
  await page.click('.dlg button.primary:text-is("OK")');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed .fld.cite')[1]?.textContent === '(Lê, 2021)');

  step('Chuột phải trích dẫn đầu › Sửa trích dẫn…: Trang 12 → (Nguyễn & Trần, 2020, tr. 12)');
  await page.click('#a .fld.cite', { button: 'right' });
  await page.click('.pop-menu button:has-text("Sửa trích dẫn")');
  await page.fill('input[aria-label="Trang"]', '12');
  await page.click('.dlg button.primary:text-is("OK")');
  await page.waitForFunction(() => document.querySelector('#a .fld.cite')?.textContent === '(Nguyễn & Trần, 2020, tr. 12)');

  step('Đoạn trống › Tài liệu tham khảo ▾ › "Tài liệu tham khảo": tiêu đề + 2 mục APA xếp ABC (Lê trước Nguyễn), tên sách nghiêng');
  await endOf('#c');
  await page.click('.ribbon .rb-btn:has(.rb-label:text-is("Tài liệu tham khảo")), .ribbon button:has(.rb-label:text-is("Tài liệu tham khảo"))');
  await page.click('.pop-menu button.pm-item:has(.pm-title:text-is("Tài liệu tham khảo"))');
  await page.waitForSelector('.body-ed .biblio .biblio-e');
  const ents = () => page.$$eval('.body-ed .biblio .biblio-e', (l) => l.map((e) => e.textContent));
  expect.equal(await page.$eval('.body-ed .biblio .biblio-h', (e) => e.textContent), 'Tài liệu tham khảo');
  let e = await ents();
  expect.equal(e.length, 2);
  expect.ok(e[0].startsWith('Lê, M. (2021).') && e[1].startsWith('Nguyễn, V. A., & Trần, T. B. (2020).'), e.join(' | '));
  expect.equal(await page.$eval('.body-ed .biblio .biblio-e:nth-of-type(3) i', (x) => x.textContent), 'Kinh tế số Việt Nam');

  step('Kiểu trích dẫn APA → IEEE: trích dẫn thành [1, tr. 12] / [2] theo thứ tự trích, danh mục đánh số [1] [2]');
  await page.selectOption('.ribbon select[aria-label="Kiểu trích dẫn"]', { label: 'IEEE' });
  await page.waitForFunction(() => document.querySelector('#a .fld.cite')?.textContent === '[1, tr. 12]');
  expect.deepEqual(await cites(), ['[1, tr. 12]', '[2]']);
  e = await ents();
  expect.ok(e[0].startsWith('[1] V. A. Nguyễn và T. B. Trần') && e[1].startsWith('[2] M. Lê'), e.join(' | '));

  step('Quản lý nguồn: Danh sách chính và hiện tại đều có 2 nguồn, ✓ đã trích dẫn, nút Xóa khóa với nguồn đang trích');
  await page.click('.ribbon button:has(.rb-label:text-is("Quản lý nguồn"))');
  await page.waitForSelector('[aria-label="Danh sách hiện tại"]');
  expect.equal(await page.$$eval('[aria-label="Danh sách chính"] [role=option]', (l) => l.length), 2);
  expect.deepEqual(await page.$$eval('[aria-label="Danh sách hiện tại"] .bib-mark', (l) => l.map((x) => x.textContent)), ['✓', '✓']);
  await page.click('[aria-label="Danh sách hiện tại"] [role=option]:first-child');
  expect.ok(await page.isDisabled('.dlg button:text-is("Xóa")'), 'không xóa được nguồn đang trích dẫn');
  expect.ok((await page.textContent('.bib-prev')).includes('Tài liệu tham khảo: ['), 'xem trước theo kiểu IEEE');
  await page.click('.dlg button.primary:text-is("Đóng")');

  step('Chuột phải danh mục › menu có Cập nhật/Chuyển thành văn bản tĩnh/Xóa; Ctrl+Z hoàn tác xóa trích dẫn');
  await page.click('.body-ed .biblio', { button: 'right' });
  expect.ok(await page.isVisible('.pop-menu button:has-text("Chuyển danh mục thành văn bản tĩnh")'));
  await page.keyboard.press('Escape');
  await page.click('#b .fld.cite', { button: 'right' });
  await page.click('.pop-menu button:has-text("Xóa trích dẫn")');
  expect.equal((await cites()).length, 1);
  await page.click('#z');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed .fld.cite').length === 2);

  step('Lưu DOCX → customXml b:Sources (IEEE, 2 nguồn), 2 w:citation + CITATION, khối Bibliographies; LibreOffice hiện chữ');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'citation.docx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile, re, docx
z = zipfile.ZipFile(sys.argv[1]); x = z.read('word/document.xml').decode()
docx.Document(sys.argv[1])
items = [n for n in z.namelist() if re.match(r'customXml/item\\d+\\.xml$', n)]
src = z.read(items[0]).decode() if items else ''
print(json.dumps({'items': len(items), 'style': re.findall(r'StyleName="([^"]+)"', src), 'tags': re.findall(r'<b:Tag>([^<]+)</b:Tag>', src), 'cit': x.count('<w:citation/>'), 'instr': re.findall(r'CITATION [^"]+', x), 'bib': 'Bibliographies' in x}))`, p]).toString());
  expect.deepEqual(info, { items: 1, style: ['IEEE'], tags: ['Ngu20', 'ChoGiuCho1'], cit: 2, instr: ['CITATION Ngu20 \\l 1066 \\p 12 ', 'CITATION ChoGiuCho1 \\l 1066 '], bib: true });
  execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', out, p], { stdio: 'ignore', timeout: 120000 });
  const txt = execFileSync('pdftotext', [join(out, 'citation.pdf'), '-']).toString();
  expect.ok(txt.includes('[1, tr. 12]') && txt.includes('Tài liệu tham khảo') && txt.includes('Kinh tế số Việt Nam'), txt.slice(0, 400));
  await page.$eval('.body-ed .biblio', (el) => el.scrollIntoView({ block: 'center' }));
  await page.screenshot({ path: join(out, 'writer-citation.png') });
};
