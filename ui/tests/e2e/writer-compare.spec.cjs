/* L9 (P2): Xem lại › So sánh như Word cho Windows:
   So sánh hai phiên bản… (tài liệu gốc = tài liệu đang mở, tài liệu đã sửa = tệp DOCX; Đổi chỗ; nhãn thay đổi; theo từ/ký tự)
   → kết quả mở ở tài liệu mới: chữ thêm/bỏ là thay đổi đã theo dõi (đúng tên nhãn), định dạng của bản sửa, Chấp nhận/Từ chối,
   chuột phải, Hoàn tác, lưu DOCX w:ins/w:del. Kết hợp…: giữ thay đổi đã theo dõi của người khác (đúng tên), phần khác ghi nhãn. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])';
  const rev = join(out, 'cmp-ban-sua.docx'), rev2 = join(out, 'cmp-ban-binh.docx');
  execFileSync('python3', ['-I', '-c', `
import sys, zipfile, re, docx
def make(path, tracked):
    d = docx.Document()
    d.add_paragraph('Báo cáo tổng kết năm 2026')
    d.add_paragraph('Doanh thu đạt 120 tỷ đồng.')
    p = d.add_paragraph('Trân trọng')
    if tracked: p.add_run(' cảm ơn')
    p.add_run('.')
    p = d.add_paragraph('Ghi chú '); p.add_run('quan trọng').bold = True; p.add_run(': hoàn thành.')
    d.save(path)
    if tracked:
        z = zipfile.ZipFile(path); files = {n: z.read(n) for n in z.namelist()}; z.close()
        x = files['word/document.xml'].decode()
        x = re.sub(r'(<w:r>(?:(?!<w:r>).)*?cảm ơn</w:t></w:r>)', r'<w:ins w:id="91" w:author="Bình" w:date="2026-12-10T08:00:00Z">\\1</w:ins>', x, count=1, flags=re.S)
        assert 'w:author="Bình"' in x
        files['word/document.xml'] = x.encode()
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            for n, b in files.items(): z.writestr(n, b)
make(sys.argv[1], False); make(sys.argv[2], True)`, rev, rev2]);

  await page.goto(baseURL + '#writer');
  await page.waitForSelector(`${H} .body-ed`);
  const ORIG = '<p>Báo cáo tổng kết năm 2026</p><p>Doanh thu đạt 100 tỷ đồng.</p><p>Đoạn này sẽ bị bỏ.</p><p>Trân trọng.</p>';
  await page.evaluate((h) => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = h; ed.dispatchEvent(new Event('input', { bubbles: true }));
  }, ORIG);
  await page.waitForTimeout(300);
  const tab = (name) => page.click(`${H} nav.tabs button.tab:text-is("${name}")`);
  const menu = (item) => page.click(`.pop-menu button:has-text("${item}")`);
  const toast = () => page.$$eval('.toast', (t) => t.map((x) => x.textContent).join(' | '));
  const marks = () => page.$eval(`${H} .body-ed`, (e) => ({
    ins: [...e.querySelectorAll('ins.tc')].map((x) => [x.textContent.trim(), x.dataset.author]),
    del: [...e.querySelectorAll('del.tc')].map((x) => [x.textContent.trim(), x.dataset.author]),
  }));
  const paras = () => page.$eval(`${H} .body-ed`, (e) => [...e.querySelectorAll(':scope > p')].map((p) => p.textContent.replace(/\s+/g, ' ').trim()));
  const D = '.dlg[aria-label="So sánh tài liệu"]';

  step('Xem lại › So sánh › So sánh hai phiên bản… → hộp thoại: gốc = tài liệu đang mở, OK mờ khi chưa chọn bản sửa; chọn cùng một tài liệu thì báo lỗi');
  await tab('Xem lại');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("So sánh"))`);
  await menu('So sánh hai phiên bản…');
  await page.waitForSelector(D);
  expect.equal(await page.$eval(`${D} select[aria-label="Tài liệu gốc"]`, (s) => s.value), 'cur');
  expect.ok(await page.$eval(`${D} button:text-is("OK")`, (b) => b.disabled), 'OK mờ khi chưa có tài liệu đã sửa');
  await page.selectOption(`${D} select[aria-label="Tài liệu đã sửa"]`, 'cur');
  expect.ok((await page.$eval(D, (d) => d.textContent)).includes('Hai tài liệu phải khác nhau'));
  expect.ok(await page.$eval(`${D} button:text-is("OK")`, (b) => b.disabled));

  step('Duyệt tìm tài liệu đã sửa (DOCX) → Đổi chỗ hai lần → nhãn "Kiểm định" → OK → tài liệu mới "Kết quả so sánh 1.docx"');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click(`${D} button[aria-label="Duyệt tìm tài liệu đã sửa"]`)]);
  await ch.setFiles(rev);
  await page.waitForFunction((D) => document.querySelector(`${D} select[aria-label="Tài liệu đã sửa"]`).value === 'file', D);
  await page.click(`${D} button:has-text("Đổi chỗ")`);
  expect.equal(await page.$eval(`${D} select[aria-label="Tài liệu gốc"]`, (s) => s.value), 'file');
  await page.click(`${D} button:has-text("Đổi chỗ")`);
  expect.equal(await page.$eval(`${D} select[aria-label="Tài liệu gốc"]`, (s) => s.value), 'cur');
  await page.fill(`${D} input[aria-label="Ghi nhãn thay đổi"]`, 'Kiểm định');
  await page.click(`${D} button:text-is("OK")`);
  await page.waitForSelector('.doc-tab.on:has-text("Kết quả so sánh 1.docx")', { timeout: 10000 });
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed ins.tc'), null, { timeout: 10000 });
  const m = await marks();
  expect.deepEqual(m.del.map((x) => x[0]), ['100', 'Đoạn này sẽ bị bỏ.']);
  expect.deepEqual(m.ins.map((x) => x[0]), ['120', 'Ghi chú quan trọng: hoàn thành.']);
  expect.ok([...m.ins, ...m.del].every((x) => x[1] === 'Kiểm định'), JSON.stringify(m));
  expect.ok(await page.$eval(`${H} .body-ed`, (e) => !!e.querySelector('ins.tc b, ins.tc strong, ins.tc [style*="font-weight"]')), 'chữ thêm giữ đậm của bản sửa');
  expect.ok((await toast()).includes('2 chỗ chèn, 2 chỗ xóa'), await toast());
  expect.ok(await page.$eval('.doc-tab.on .dt-name', (e) => e.textContent.endsWith('•')), 'tài liệu kết quả chưa lưu');

  step('Chuột phải chữ thêm → Chấp nhận/Từ chối thay đổi; Chấp nhận tất cả = bản sửa (đoạn bị xóa mất luôn, như Word); Ctrl+Z trả lại các thay đổi');
  await page.click(`${H} .body-ed ins.tc`, { button: 'right' });
  await page.waitForSelector('.pop-menu button:has-text("Chấp nhận thay đổi")');
  expect.ok(await page.$('.pop-menu button:has-text("Từ chối thay đổi")'));
  await page.keyboard.press('Escape');
  await tab('Xem lại');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Chấp nhận")) .rb-caret`);
  await menu('Chấp nhận tất cả thay đổi');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .body-ed .tc'));
  expect.deepEqual(await paras(), ['Báo cáo tổng kết năm 2026', 'Doanh thu đạt 120 tỷ đồng.', 'Trân trọng.', 'Ghi chú quan trọng: hoàn thành.']);
  await page.click(`${H} .body-ed p`);
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .body-ed .tc').length === 4);

  step('Từ chối tất cả = bản gốc; Hoàn tác; lưu kết quả → DOCX có w:ins/w:del tên "Kiểm định"');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Từ chối")) .rb-caret`);
  await menu('Từ chối tất cả thay đổi');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .body-ed .tc'));
  expect.deepEqual(await paras(), ['Báo cáo tổng kết năm 2026', 'Doanh thu đạt 100 tỷ đồng.', 'Đoạn này sẽ bị bỏ.', 'Trân trọng.']);
  await page.click(`${H} .body-ed p`);
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .body-ed .tc').length === 4);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'cmp-ket-qua-e2e.docx'); await dl.saveAs(p);
  const x = execFileSync('python3', ['-I', '-c', 'import sys, zipfile; print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', p]).toString();
  expect.ok(/<w:ins [^>]*w:author="Kiểm định"/.test(x) && /<w:del [^>]*w:author="Kiểm định"/.test(x) && x.includes('<w:delText'), 'DOCX có w:ins/w:del');
  expect.ok(/<w:rPr><w:del w:id="\d+" w:author="Kiểm định"[^>]*\/><\/w:rPr><\/w:pPr><w:del /.test(x), 'đoạn bị xóa: dấu đoạn cũng bị xóa (w:pPr/w:rPr/w:del)');

  step('LibreOffice đọc tệp kết quả: chấp nhận hết ra đúng bản sửa');
  const lo = execFileSync('python3', ['-I', '-c', `
import sys, subprocess, tempfile, os, zipfile, re
d = tempfile.mkdtemp()
subprocess.run(['soffice', '--headless', '--convert-to', 'odt', '--outdir', d, sys.argv[1]], check=True, capture_output=True, timeout=120)
x = zipfile.ZipFile(os.path.join(d, os.path.basename(sys.argv[1])[:-5] + '.odt')).read('content.xml').decode()
print(len(re.findall('<text:changed-region', x)))`, p], { timeout: 150000 }).toString().trim();
  expect.ok(+lo >= 4, `LibreOffice thấy ${lo} vùng thay đổi`);

  step('Quay lại tài liệu gốc › Kết hợp bản rà soát… với tệp có thay đổi của "Bình" → giữ tên Bình, phần khác ghi nhãn "Tổng hợp"');
  await page.click('.doc-tab:not(.home):not(:has-text("Kết quả"))');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent.includes('Đoạn này sẽ bị bỏ'));
  await tab('Xem lại');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("So sánh"))`);
  await menu('Kết hợp bản rà soát của nhiều người…');
  const K = '.dlg[aria-label="Kết hợp tài liệu"]';
  await page.waitForSelector(K);
  expect.ok((await page.$eval(K, (d) => d.textContent)).includes('Ghi nhãn thay đổi chưa đánh dấu là'));
  const [ch2] = await Promise.all([page.waitForEvent('filechooser'), page.click(`${K} button[aria-label="Duyệt tìm tài liệu đã sửa"]`)]);
  await ch2.setFiles(rev2);
  await page.waitForFunction((K) => document.querySelector(`${K} select[aria-label="Tài liệu đã sửa"]`).value === 'file', K);
  await page.fill(`${K} input[aria-label="Ghi nhãn thay đổi"]`, 'Tổng hợp');
  await page.click(`${K} label:has-text("Theo ký tự") input`);
  await page.click(`${K} button:text-is("OK")`);
  await page.waitForSelector('.doc-tab.on:has-text("Kết quả kết hợp 2.docx")', { timeout: 10000 });
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed ins.tc'), null, { timeout: 10000 });
  const k = await marks();
  expect.ok(k.ins.some((x) => x[0] === 'cảm ơn' && x[1] === 'Bình'), JSON.stringify(k.ins));
  expect.ok(k.del.some((x) => x[0] === '0' && x[1] === 'Tổng hợp') && k.ins.some((x) => x[0] === '2' && x[1] === 'Tổng hợp'), 'theo ký tự: 100 → 120 chỉ đổi một chữ số ' + JSON.stringify(k));
  expect.ok(await page.$eval(`${H} .body-ed`, (e) => { const a = e.querySelector('ins.tc[data-author="Bình"]'), b = e.querySelector('ins.tc[data-author="Tổng hợp"]'); return a && b && a.className !== b.className; }), 'mỗi người một màu');
  await tab('Xem lại');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Chấp nhận")) .rb-caret`);
  await menu('Chấp nhận tất cả thay đổi');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .body-ed .tc'));
  expect.deepEqual(await paras(), ['Báo cáo tổng kết năm 2026', 'Doanh thu đạt 120 tỷ đồng.', 'Trân trọng cảm ơn.', 'Ghi chú quan trọng: hoàn thành.']);
  await page.screenshot({ path: join(out, 'writer-compare.png') });
};
