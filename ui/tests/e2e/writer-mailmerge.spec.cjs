/* L5 (P2): Trộn thư như Word cho Windows (tab Thư tín):
   Bắt đầu trộn thư (Thư/Thư mục/Tài liệu bình thường) → Chọn người nhận (XLSX có hộp Chọn bảng, Nhập danh sách mới)
   → Sửa danh sách người nhận (bỏ chọn, tìm trùng lặp, lọc, sắp xếp, sửa danh sách tự nhập) → Khối địa chỉ, Dòng chào,
   Chèn trường trộn (menu + hộp thoại), Tô sáng trường trộn → Xem trước kết quả (điều hướng, ô số bản ghi, Tìm người nhận,
   Kiểm tra lỗi) → Hoàn tất và trộn (Sửa từng tài liệu = tài liệu mới mỗi người một section; In tài liệu = mở trang In);
   chuột phải trường trộn; Hoàn tác giữ xem trước; phím Alt+Shift+K/N; lưu DOCX có MERGEFIELD «Tên». */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])';
  const src = join(out, 'mm-khach.xlsx');
  execFileSync('python3', ['-I', '-c', `
import sys, openpyxl
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Khách hàng'
ws.append(['Danh xưng', 'Họ và tên', 'Cơ quan', 'Địa chỉ', 'Tỉnh', 'Số tiền'])
ws.append(['Ông', 'Nguyễn Văn A', 'Công ty X', '12 Lê Lợi', 'Huế', 1250000])
ws.append(['Bà', 'Trần Thị B', 'Sở Y', '3 Trần Phú', 'Hà Nội', 300000])
ws.append(['Ông', 'Lê Văn C', None, '5 Hùng Vương', 'Huế', 500000])
ws.append(['Bà', 'Trần Thị B', 'Sở Y', '3 Trần Phú', 'Hà Nội', 300000])
for r in range(2, 6): ws.cell(r, 6).number_format = '#,##0'
w2 = wb.create_sheet('Ghi chú'); w2['A1'] = 'x'
wb.save(sys.argv[1])`, src]);

  await page.goto(baseURL + '#writer');
  await page.waitForSelector(`${H} .body-ed`);
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = '<p id="p0">Địa chỉ: </p><p id="p2">Chào</p><p id="p3">Số tiền phải trả: </p><p id="p4">Trân trọng.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  const caretEnd = (sel) => page.evaluate((sel) => {
    const p = document.querySelector('.doc-host:not([hidden]) ' + sel); p.closest('[contenteditable]').focus();
    const r = document.createRange(); r.selectNodeContents(p); r.collapse(false);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  }, sel);
  const tab = (name) => page.click(`${H} nav.tabs button.tab:text-is("${name}")`);
  const rb = (label) => `${H} .ribbon button:has(.rb-label:text-is("${label}")), ${H} .ribbon button[title^="${label}"]`;
  const disabled = (label) => page.$eval(`${H} .ribbon button:has(.rb-label:text-is("${label}"))`, (b) => b.disabled);
  const menu = (item) => page.click(`.pop-menu button:has-text("${item}")`);
  const text = (sel) => page.$eval(`${H} ${sel}`, (e) => e.textContent);
  const toast = () => page.$$eval('.toast', (t) => t.map((x) => x.textContent).join(' | '));

  step('Tab Thư tín như Word: chưa có người nhận thì Sửa danh sách, Chèn trường trộn, Xem trước, Hoàn tất mờ');
  await tab('Thư tín');
  for (const l of ['Sửa danh sách người nhận', 'Chèn trường trộn', 'Xem trước kết quả', 'Hoàn tất và trộn', 'Khối địa chỉ', 'Dòng chào', 'Tô sáng trường trộn']) expect.ok(await disabled(l), `${l} phải mờ khi chưa chọn người nhận`);
  expect.ok(!(await disabled('Bắt đầu trộn thư')) && !(await disabled('Chọn người nhận')));

  step('Bắt đầu trộn thư › Thư; Chọn người nhận › Dùng danh sách có sẵn… (XLSX) → hộp Chọn bảng → 4 người nhận');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Bắt đầu trộn thư"))`);
  await menu('Thư');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Chọn người nhận"))`);
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), menu('Dùng danh sách có sẵn…')]);
  await chooser.setFiles(src);
  await page.waitForSelector('.dlg[aria-label="Chọn bảng"]');
  expect.deepEqual(await page.$$eval('.dlg[aria-label="Chọn bảng"] tbody tr td:first-child', (t) => t.map((x) => x.textContent)), ['Khách hàng$', 'Ghi chú$']);
  expect.ok(await page.$eval('.dlg[aria-label="Chọn bảng"] input[type=checkbox]', (e) => e.checked), 'Hàng đầu tiên chứa tiêu đề cột bật sẵn');
  await page.click('.dlg[aria-label="Chọn bảng"] button:text-is("OK")');
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã chọn 4 người nhận')));
  for (const l of ['Sửa danh sách người nhận', 'Chèn trường trộn', 'Xem trước kết quả', 'Hoàn tất và trộn']) expect.ok(!(await disabled(l)), `${l} phải bật sau khi chọn người nhận`);

  step('Khối địa chỉ: dò trường địa chỉ, xem trước người nhận 1, OK chèn các trường mỗi dòng một trường');
  await caretEnd('#p0');
  await page.click(rb('Khối địa chỉ'));
  const AB = '.dlg[aria-label="Chèn khối địa chỉ"]';
  await page.waitForSelector(AB);
  expect.equal(await page.$eval(`${AB} .mm-prev`, (e) => e.innerText.trim()), 'Ông\nNguyễn Văn A\nCông ty X\n12 Lê Lợi\nHuế');
  await page.click(`${AB} label:has-text("Danh_xưng") input`); // bỏ Danh xưng
  await page.click(`${AB} button[aria-label="Người nhận sau"]`);
  expect.equal(await page.$eval(`${AB} .mm-prev`, (e) => e.innerText.trim()), 'Trần Thị B\nSở Y\n3 Trần Phú\nHà Nội');
  await page.click(`${AB} button:text-is("OK")`);
  expect.deepEqual(await page.$$eval(`${H} #p0 .mf`, (m) => m.map((x) => x.dataset.mf)), ['Họ_và_tên', 'Cơ_quan', 'Địa_chỉ', 'Tỉnh']);
  expect.equal(await page.$$eval(`${H} #p0 br`, (b) => b.length), 3);

  step('Dòng chào: Kính gửi «Danh_xưng» «Họ_và_tên», xem trước "Kính gửi Ông Nguyễn Văn A,"');
  await page.evaluate(() => { const p = document.querySelector('.doc-host:not([hidden]) #p2'); p.innerHTML = '<br>'; });
  await caretEnd('#p2');
  await page.click(rb('Dòng chào'));
  const GL = '.dlg[aria-label="Chèn dòng chào"]';
  await page.waitForSelector(GL);
  expect.equal(await page.$eval(`${GL} .mm-prev`, (e) => e.textContent), 'Kính gửi Ông Nguyễn Văn A,');
  await page.click(`${GL} button:text-is("OK")`);
  expect.equal((await text('#p2')).trim(), 'Kính gửi «Danh_xưng» «Họ_và_tên»,');

  step('Chèn trường trộn: mũi tên mở danh sách trường; nút chính mở hộp Chèn trường trộn (Chèn rồi Đóng như Word)');
  await caretEnd('#p3');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Chèn trường trộn")) .rb-caret`);
  expect.deepEqual(await page.$$eval('.pop-menu button', (b) => b.map((x) => x.textContent.trim()).filter(Boolean)), ['Danh_xưng', 'Họ_và_tên', 'Cơ_quan', 'Địa_chỉ', 'Tỉnh', 'Số_tiền']);
  await menu('Số_tiền');
  await page.evaluate(() => { const p = document.querySelector('.doc-host:not([hidden]) #p3'); p.appendChild(document.createTextNode(' đồng (')); });
  await caretEnd('#p3');
  await page.keyboard.press('Alt+Shift+F');
  const IF = '.dlg[aria-label="Chèn trường trộn"]';
  await page.waitForSelector(IF);
  await page.selectOption(`${IF} select`, 'Tỉnh');
  await page.click(`${IF} button:text-is("Chèn")`);
  expect.ok(await page.$(`${IF} button:text-is("Đóng")`), 'sau khi chèn nút Hủy thành Đóng');
  await page.click(`${IF} button:text-is("Đóng")`);
  expect.deepEqual(await page.$$eval(`${H} #p3 .mf`, (m) => m.map((x) => x.textContent)), ['«Số_tiền»', '«Tỉnh»']);

  step('Tô sáng trường trộn: nền xám mọi trường; bấm lại thì tắt');
  await page.click(rb('Tô sáng trường trộn'));
  expect.equal(await page.$eval(`${H} #p3 .mf`, (e) => getComputedStyle(e).backgroundColor), 'rgb(212, 212, 212)');
  expect.ok(await page.$eval(`${H} .ribbon button:has(.rb-label:text-is("Tô sáng trường trộn"))`, (b) => b.className.includes('active')));

  step('Xem trước kết quả: trường hiện giá trị (số tiền theo định dạng ô), điều hướng ◀ ▶, gõ số bản ghi');
  await page.click(rb('Xem trước kết quả'));
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('Nguyễn Văn A'));
  expect.equal((await text('#p2')).trim(), 'Kính gửi Ông Nguyễn Văn A,');
  expect.equal((await text('#p3')).trim(), 'Số tiền phải trả: 1.250.000 đồng (Huế');
  expect.equal(await page.$eval(`${H} input[aria-label="Người nhận"]`, (e) => e.value), '1');
  expect.ok(await page.$eval(`${H} .ribbon button[title^="Người nhận đầu tiên"]`, (b) => b.disabled), 'đang ở người nhận đầu thì nút Đầu tiên mờ');
  await page.click(`${H} .ribbon button[title^="Người nhận sau"]`);
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('Bà Trần Thị B'));
  await page.fill(`${H} input[aria-label="Người nhận"]`, '3'); await page.keyboard.press('Enter');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('Lê Văn C'));
  expect.equal(await page.$eval(`${H} #p0`, (e) => e.innerText.trim()), 'Địa chỉ: Lê Văn C\n\n5 Hùng Vương\nHuế');
  await page.click(`${H} .ribbon button[title^="Người nhận cuối cùng"]`);
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('Bà Trần Thị B'));
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) input[aria-label="Người nhận"]').value === '4');
  expect.ok(await page.$eval(`${H} .ribbon button[title^="Người nhận sau"]`, (b) => b.disabled), 'ở người nhận cuối thì nút Sau mờ');

  step('Hoàn tác khi đang xem trước: bỏ trường vừa chèn, các trường còn lại vẫn hiện giá trị; Làm lại');
  await caretEnd('#p4');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) #p3 .mf').length === 1);
  await page.waitForTimeout(150);
  expect.ok((await text('#p2')).includes('Bà Trần Thị B'), 'trường còn lại vẫn xem trước sau Hoàn tác');
  await page.keyboard.press('ControlOrMeta+y');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) #p3 .mf').length === 2);
  await page.waitForTimeout(150);
  expect.ok((await text('#p3')).includes('Hà Nội'), 'trường được làm lại cũng hiện giá trị');

  step('Sửa danh sách người nhận: Tìm trùng lặp → bỏ mục trùng; Lọc Tỉnh = Huế; sắp xếp theo tiêu đề cột');
  await page.click(rb('Sửa danh sách người nhận'));
  const RD = '.dlg[aria-label="Người nhận thư trộn"]';
  await page.waitForSelector(RD);
  expect.equal(await page.$$eval(`${RD} tbody tr`, (r) => r.length), 4);
  await page.click(`${RD} button:text-is("Tìm trùng lặp…")`);
  expect.equal(await page.$$eval(`${RD} tbody tr`, (r) => r.length), 2);
  await page.click(`${RD} tbody tr:nth-child(2) input[type=checkbox]`);
  await page.click(`${RD} button:text-is("Hiện tất cả")`);
  expect.ok((await page.$eval(RD, (d) => d.textContent)).includes('3 / 4 người nhận'));
  await page.click(`${RD} button:text-is("Lọc…")`);
  const FS = '.dlg[aria-label="Lọc và sắp xếp"]';
  await page.waitForSelector(FS);
  await page.selectOption(`${FS} select[aria-label="Trường lọc 1"]`, 'Tỉnh');
  await page.fill(`${FS} input[aria-label="Giá trị so sánh 1"]`, 'Huế');
  await page.click(`${FS} button:text-is("OK")`);
  await page.waitForSelector(RD);
  expect.equal(await page.$$eval(`${RD} tbody tr`, (r) => r.length), 2);
  await page.click(`${RD} thead th:has-text("Họ_và_tên")`); await page.click(`${RD} thead th:has-text("Họ_và_tên")`); // giảm dần
  expect.deepEqual(await page.$$eval(`${RD} tbody tr td:nth-child(4)`, (t) => t.map((x) => x.textContent)), ['Nguyễn Văn A', 'Lê Văn C']);
  await page.click(`${RD} thead th:has-text("Họ_và_tên")`); // tăng dần
  await page.click(`${RD} button:text-is("OK")`);
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('Lê Văn C'));
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) input[aria-label="Người nhận"]').value === '1', null, { timeout: 3000 });

  step('Tìm người nhận (Tìm mục) "Nguyễn" → nhảy tới người nhận 2; Kiểm tra lỗi báo không có lỗi');
  await page.click(rb('Tìm người nhận'));
  await page.fill('.dlg[aria-label="Tìm mục"] input[aria-label="Tìm"]', 'Nguyễn');
  await page.click('.dlg[aria-label="Tìm mục"] button:text-is("Tìm tiếp")');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('Nguyễn Văn A'));
  await page.click('.dlg[aria-label="Tìm mục"] button:text-is("Hủy")');
  await page.click(rb('Kiểm tra lỗi'));
  await page.waitForSelector('.dlg[aria-label="Kiểm tra lỗi trộn thư"]');
  expect.ok((await page.$eval('.dlg[aria-label="Kiểm tra lỗi trộn thư"]', (d) => d.textContent)).includes('Không tìm thấy lỗi trộn thư nào. 2 người nhận'));
  await page.click('.dlg[aria-label="Kiểm tra lỗi trộn thư"] button:text-is("OK")');

  step('Trường không có trong nguồn dữ liệu → Kiểm tra lỗi liệt kê; chuột phải trường › Xóa trường trộn');
  await page.evaluate(() => { const p = document.querySelector('.doc-host:not([hidden]) #p4'); p.insertAdjacentHTML('beforeend', '<span class="fld mf" data-mf="Mã_số" contenteditable="false">«Mã_số»</span>'); });
  await page.click(rb('Kiểm tra lỗi'));
  await page.waitForSelector('.dlg[aria-label="Kiểm tra lỗi trộn thư"]');
  expect.ok((await page.$eval('.dlg[aria-label="Kiểm tra lỗi trộn thư"]', (d) => d.textContent)).includes('«Mã_số»'));
  await page.click('.dlg[aria-label="Kiểm tra lỗi trộn thư"] button:text-is("OK")');
  await page.click(`${H} #p4 .mf`, { button: 'right' });
  expect.ok(await page.$('.pop-menu button:has-text("Đổi thành trường khác")'), 'menu chuột phải có Đổi thành trường khác');
  await page.click('.pop-menu button:has-text("Xóa trường trộn")');
  expect.equal(await page.$$eval(`${H} #p4 .mf`, (m) => m.length), 0);

  step('Hoàn tất và trộn › Sửa từng tài liệu… → Tất cả (2) → tài liệu mới "Thư trộn 1.docx": 2 người nhận, ngắt section giữa, không còn trường');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Hoàn tất và trộn"))`);
  await menu('Sửa từng tài liệu…');
  const MD = '.dlg[aria-label="Trộn vào tài liệu mới"]';
  await page.waitForSelector(MD);
  expect.ok((await page.$eval(MD, (d) => d.textContent)).includes('Tất cả (2)'));
  await page.click(`${MD} button:text-is("OK")`);
  await page.waitForSelector('.doc-tab.on:has-text("Thư trộn 1.docx")');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent.includes('Kính gửi'), null, { timeout: 10000 });
  const merged = await page.$eval(`${H} .body-ed`, (e) => ({ t: e.textContent, sec: e.querySelectorAll('.brk[data-brk^="sec"]').length, mf: e.querySelectorAll('.mf').length }));
  expect.ok(merged.t.includes('Kính gửi Ông Lê Văn C,') && merged.t.includes('Kính gửi Ông Nguyễn Văn A,'), merged.t);
  expect.ok(merged.t.includes('Số tiền phải trả: 1.250.000 đồng (Huế'));
  expect.equal(merged.sec, 1); expect.equal(merged.mf, 0);
  expect.ok(await page.$eval('.doc-tab.on .dt-name', (e) => e.textContent.endsWith('•')), 'tài liệu kết quả chưa lưu');

  step('Quay lại thư gốc: In tài liệu… (Alt+Shift+M) → Bản ghi hiện tại → tài liệu mới 1 người nhận và trang In mở ra');
  await page.click('.doc-tab:not(.home):not(:has-text("trộn"))');
  await page.waitForSelector(`${H} #p2`);
  await caretEnd('#p4');
  await page.keyboard.press('Alt+Shift+M');
  await page.waitForSelector('.dlg[aria-label="Trộn vào máy in"]');
  await page.click('.dlg[aria-label="Trộn vào máy in"] label:has-text("Bản ghi hiện tại") input');
  await page.click('.dlg[aria-label="Trộn vào máy in"] button:text-is("OK")');
  await page.waitForSelector('.doc-tab.on:has-text("Thư trộn 2.docx")');
  await page.waitForSelector(`${H} .backstage .bs-nav button.on:has-text("In")`, { timeout: 10000 });
  await page.keyboard.press('Escape');
  const one = await page.$eval(`${H} .body-ed`, (e) => ({ t: e.textContent, sec: e.querySelectorAll('.brk[data-brk^="sec"]').length }));
  expect.ok(one.t.includes('Nguyễn Văn A') && !one.t.includes('Lê Văn C'), one.t); expect.equal(one.sec, 0);

  step('Lưu thư gốc (đang xem trước) → DOCX có MERGEFIELD «Tên», không ghi giá trị xem trước');
  await page.click('.doc-tab:not(.home):not(:has-text("trộn"))');
  await page.waitForSelector(`${H} #p2`);
  await caretEnd('#p4');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'mm-main-e2e.docx'); await dl.saveAs(p);
  const x = execFileSync('python3', ['-I', '-c', 'import sys, zipfile; print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', p]).toString();
  expect.ok(x.includes('MERGEFIELD Họ_và_tên') && x.includes('MERGEFIELD Số_tiền') && x.includes('«Danh_xưng»'), 'có MERGEFIELD');
  expect.ok(!x.includes('Nguyễn Văn A'), 'không ghi giá trị xem trước vào tệp');

  step('Alt+Shift+K tắt xem trước → trường hiện «Tên»; Tài liệu Word bình thường → bỏ danh sách, các nút mờ lại');
  await page.keyboard.press('Alt+Shift+K');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) #p2').textContent.includes('«Họ_và_tên»'));
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Bắt đầu trộn thư"))`);
  await menu('Tài liệu Word bình thường');
  expect.ok(await disabled('Chèn trường trộn'));
  expect.equal(await page.$$eval(`${H} .body-ed .mf`, (m) => m.length), 8, 'các trường vẫn giữ trong tài liệu');

  step('Nhập danh sách mới… → 2 người, đổi tên cột → OK; Sửa danh sách › Sửa… thêm người thứ 3; Thư mục trộn nối liền');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Chọn người nhận"))`);
  await menu('Nhập danh sách mới…');
  const NL = '.dlg[aria-label="Danh sách địa chỉ mới"]';
  await page.waitForSelector(NL);
  await page.fill(`${NL} input[aria-label="Danh xưng hàng 1"]`, 'Ông');
  await page.fill(`${NL} input[aria-label="Họ và tên hàng 1"]`, 'Phạm D');
  await page.fill(`${NL} input[aria-label="Tên cột 5"]`, 'Tỉnh');
  await page.fill(`${NL} input[aria-label="Tỉnh hàng 1"]`, 'Huế');
  await page.click(`${NL} button:text-is("Mục mới")`);
  await page.fill(`${NL} input[aria-label="Danh xưng hàng 2"]`, 'Bà');
  await page.fill(`${NL} input[aria-label="Họ và tên hàng 2"]`, 'Hoàng E');
  await page.click(`${NL} button:text-is("OK")`);
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã chọn 2 người nhận từ Danh sách mới')));
  await page.click(rb('Sửa danh sách người nhận'));
  await page.waitForSelector(RD);
  await page.click(`${RD} button:text-is("Sửa…")`);
  await page.waitForSelector('.dlg[aria-label="Sửa nguồn dữ liệu"]');
  await page.click('.dlg[aria-label="Sửa nguồn dữ liệu"] button:text-is("Mục mới")');
  await page.fill('.dlg[aria-label="Sửa nguồn dữ liệu"] input[aria-label="Họ và tên hàng 3"]', 'Vũ G');
  await page.click('.dlg[aria-label="Sửa nguồn dữ liệu"] button:text-is("OK")');
  await page.waitForSelector(RD);
  expect.equal(await page.$$eval(`${RD} tbody tr`, (r) => r.length), 3);
  await page.click(`${RD} button:text-is("OK")`);
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Bắt đầu trộn thư"))`);
  await menu('Thư mục');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Hoàn tất và trộn"))`);
  await menu('Sửa từng tài liệu…');
  await page.click('.dlg[aria-label="Trộn vào tài liệu mới"] button:text-is("OK")');
  await page.waitForSelector('.doc-tab.on:has-text("Thư mục trộn 3.docx")');
  await page.waitForFunction(() => document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent.includes('Vũ G'), null, { timeout: 10000 });
  const dir = await page.$eval(`${H} .body-ed`, (e) => ({ t: e.textContent, sec: e.querySelectorAll('.brk').length }));
  expect.ok(dir.t.includes('Kính gửi Ông Phạm D,') && dir.t.includes('Kính gửi Bà Hoàng E,'), dir.t);
  expect.equal(dir.sec, 0);
  await page.screenshot({ path: join(out, 'writer-mailmerge.png') });
};
