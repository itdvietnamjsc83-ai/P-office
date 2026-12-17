/* S31 (17/12/2026) – vận hành thử Sheet trên sổ Excel lớn như người dùng thật: 4 trang tính, 5.000 giao dịch trong Bảng Excel
   (cột tính toán dùng tham chiếu có cấu trúc), tên vùng, VLOOKUP/INDEX-MATCH theo cả cột, SUMIFS/COUNTIFS/AVERAGEIFS theo ngày,
   TEXT, EOMONTH, ROUND, SUBTOTAL, SUMPRODUCT; định dạng số/ngày/%, gộp ô, cố định ngăn, lọc, xác thực dữ liệu, định dạng có điều kiện,
   nhận xét, siêu liên kết, nhóm hàng, thiết lập trang, biểu đồ.
   Giá trị mong đợi tính bằng Python từ chính dữ liệu sinh ra (make_big_xlsx.py) và đã kiểm chéo bằng LibreOffice;
   chữ hiển thị theo định dạng Việt Nam như Excel tiếng Việt. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const dir = join(out, 'big-book'); fs.mkdirSync(dir, { recursive: true });
  const f = join(dir, 'big.xlsx');
  execFileSync('python3', ['-I', join(__dirname, '..', 'fixtures', 'make_big_xlsx.py'), f, '--no-lo'], { maxBuffer: 64 << 20 });
  const E = JSON.parse(fs.readFileSync(join(dir, 'big.expect.json'), 'utf8'));
  const errors = []; page.on('pageerror', (e) => errors.push(e.message));
  page.setDefaultTimeout(60000);

  const nb = page.locator('.namebox:visible').first();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); await page.waitForTimeout(30); };
  const focusAddr = () => page.locator('.cells:visible td.focus').first().getAttribute('data-a');
  const txt = async (a) => { const l = page.locator(`.cells:visible td[data-a="${a}"]`).first(); if (!(await l.count())) { await go(a); } return (await page.locator(`.cells:visible td[data-a="${a}"]`).first().innerText()).replace(/[▾⏷]/g, '').trim(); };
  const tab = (name) => page.locator('.sheet-tabs:visible button').filter({ hasText: new RegExp('^\\s*' + name + '\\s*$') }).first();
  const toSheet = async (name) => { await tab(name).click(); await page.waitForTimeout(80); };
  const activeTab = async () => (await page.locator('.sheet-tabs:visible button.on').first().innerText()).trim();
  const grid = () => page.locator('.grid:visible').first();
  /** so các ô mong đợi của một trang: đi tới đầu từng hàng rồi đọc các ô đang hiện */
  const cmpCells = async (sheet, cells, label) => {
    await toSheet(sheet);
    const bad = [];
    const byRow = new Map();
    for (const [a, v] of Object.entries(cells)) { const r = +a.replace(/^[A-Z]+/, ''); if (!byRow.has(r)) byRow.set(r, []); byRow.get(r).push([a, v]); }
    for (const [r, list] of byRow) {
      await go('A' + r);
      for (const [a, v] of list) { const t = await txt(a); if (t !== v) bad.push(`${sheet}!${a}: "${t}" ≠ "${v}"`); }
    }
    expect.equal(bad.length, 0, `${label}: ${bad.slice(0, 8).join(' | ')}`);
  };
  const xlsxInfo = (file) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1])
d, g, t, m = wb['Danh mục'], wb['Giao dịch'], wb['Tổng hợp'], wb['Theo tháng']
print(json.dumps({
  'sheets': wb.sheetnames, 'active': wb.active.title,
  'names': sorted(wb.defined_names.keys()),
  'tables': {n: (v if isinstance(v, str) else v.ref) for n, v in g.tables.items()},
  'freeze': [d.freeze_panes, g.freeze_panes, m.freeze_panes],
  'merged': [str(x) for x in t.merged_cells.ranges],
  'cf': [len(d.conditional_formatting), len(g.conditional_formatting)],
  'dv': len(d.data_validations.dataValidation),
  'comment': d['A1'].comment.text if d['A1'].comment else None,
  'link': ((t['D3'].hyperlink.location or (t['D3'].hyperlink.target or '').lstrip('#')) if t['D3'].hyperlink else None),
  'charts': len(t._charts),
  'orient': t.page_setup.orientation, 'fitw': t.page_setup.fitToWidth,
  'outline': [t.row_dimensions[r].outlineLevel for r in range(6, 11)],
  'f': [g['C2'].value, g['D2'].value, g['F2'].value, g['G2'].value, g['H2'].value, g['J2'].value, t['B6'].value, t['D6'].value, t['G6'].value, m['B2'].value],
  'nf': [d['D2'].number_format, d['E2'].number_format, g['A2'].number_format, g['G2'].number_format, t['F6'].number_format, t['B3'].number_format, m['A2'].number_format],
  'autofilter': d.auto_filter.ref,
}, ensure_ascii=False))`, file], { maxBuffer: 64 << 20 }).toString());

  step('Mở sổ ~5.000 hàng (4 trang tính, Bảng Excel, tên vùng, biểu đồ): hiện nhanh, đúng trang hiện hành, không báo lỗi');
  await page.goto(baseURL);
  const t0 = Date.now();
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f);
  await page.waitForSelector('.doc-tab:has-text("big.xlsx")');
  await page.waitForFunction(() => /BÁO CÁO TỔNG HỢP/.test(document.querySelector('.cells')?.textContent ?? ''), null, { timeout: 60000 });
  const openMs = Date.now() - t0;
  expect.ok(openMs < 20000, `mở sổ mất ${openMs} ms`);
  expect.equal(await activeTab(), 'Tổng hợp', 'trang hiện hành theo tệp (activeTab)');
  expect.deepEqual(await page.locator('.sheet-tabs:visible button').evaluateAll((b) => b.map((x) => x.textContent.trim()).filter((x) => x && !/^[+‹›…]$/.test(x))).then((x) => x.slice(0, 4)), ['Danh mục', 'Giao dịch', 'Tổng hợp', 'Theo tháng']);
  const info = (await page.locator('.info-bar').count()) ? await page.locator('.info-bar').first().innerText() : '';
  expect.ok(!/Bảng|Biểu đồ|Định dạng có điều kiện|Xác thực|tên vùng/i.test(info), 'không báo thành phần chưa hỗ trợ: ' + info);

  step('Giá trị hiển thị như Excel: tra cứu, cột tính toán của bảng, SUMIFS/COUNTIFS/AVERAGEIFS theo nhóm và theo tháng, %, ngày, ROUND, TEXT');
  for (const sh of ['Tổng hợp', 'Danh mục', 'Giao dịch', 'Theo tháng']) await cmpCells(sh, E.cells[sh], 'giá trị khi mở');

  step('Phím di chuyển như Excel trên 5.000 hàng: Ctrl+↓, Ctrl+End, Ctrl+Home (ô đầu vùng không cố định), Ctrl+↑; Ô tên đi tới tên vùng');
  await toSheet('Giao dịch');
  await go('A2');
  await grid().focus();
  let tk = Date.now();
  await page.keyboard.press('ControlOrMeta+ArrowDown'); await page.waitForTimeout(100);
  expect.equal(await focusAddr(), `A${E.n_gd + 1}`, 'Ctrl+↓ tới hàng cuối dữ liệu');
  await page.keyboard.press('ControlOrMeta+End'); await page.waitForTimeout(100);
  expect.equal(await focusAddr(), `J${E.n_gd + 1}`, 'Ctrl+End tới ô cuối vùng dùng');
  const navMs = Date.now() - tk;
  await page.keyboard.press('ControlOrMeta+Home'); await page.waitForTimeout(100);
  expect.equal(await focusAddr(), 'A2', 'Ctrl+Home khi cố định hàng 1 → A2 (như Excel)');
  await page.keyboard.press('ControlOrMeta+ArrowDown'); await page.keyboard.press('ControlOrMeta+ArrowUp'); await page.waitForTimeout(100);
  expect.equal(await focusAddr(), 'A1', 'Ctrl+↑ về đầu cột');
  await go('TyLeCK');
  expect.equal(await activeTab(), 'Tổng hợp', 'Ô tên "TyLeCK" sang trang chứa tên vùng');
  expect.equal(await focusAddr(), 'B3');

  step('Sửa đơn giá ở Danh mục → VLOOKUP ở Giao dịch, SUMIFS ở Tổng hợp và Theo tháng tính lại ngay; Ctrl+Z trả lại');
  await toSheet('Danh mục');
  await go(E.edit.addr);
  tk = Date.now();
  await page.keyboard.type(String(E.edit.value)); await page.keyboard.press('Enter');
  await page.waitForTimeout(200);
  const editMs = Date.now() - tk;
  expect.ok(editMs < 3000, `sửa một ô kéo theo ~25.000 công thức: ${editMs} ms`);
  expect.equal(await txt(E.edit.addr), '99.000.000');
  await toSheet('Giao dịch');
  for (const [a, v] of Object.entries(E.edit.gd_row)) { await go(a); expect.equal(await txt(a), v, 'Giao dịch ' + a + ' sau khi sửa giá'); }
  await cmpCells('Tổng hợp', E.edit.cells['Tổng hợp'], 'Tổng hợp sau khi sửa giá');
  await cmpCells('Theo tháng', E.edit.cells['Theo tháng'], 'Theo tháng sau khi sửa giá');
  await toSheet('Danh mục');
  await grid().focus();
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(300);
  expect.equal(await txt(E.edit.addr), E.cells['Danh mục'][E.edit.addr], 'Ctrl+Z trả lại đơn giá');
  await toSheet('Tổng hợp');
  expect.equal(await txt('D11'), E.cells['Tổng hợp'].D11, 'Ctrl+Z trả lại tổng doanh thu');

  step('Lọc bảng tblGD theo Nhóm (nút ▾ ở tiêu đề): chỉ còn hàng của nhóm; SUBTOTAL(109) chỉ cộng hàng hiện; bỏ lọc trả lại');
  await toSheet('Giao dịch');
  await go('A1');
  const grp = 'Phần mềm';
  await page.locator('.cells td[data-a="D1"] .flt-btn').click();
  await page.locator('.flt-pop').waitFor();
  await page.locator('.flt-pop .flt-list label:has-text("(Chọn tất cả)") input').uncheck();
  await page.locator(`.flt-pop .flt-list label:has-text("${grp}") input`).check();
  await page.locator('.flt-pop .flt-foot button:has-text("OK")').click();
  await page.waitForTimeout(300);
  const shown = await page.$$eval('.cells td[data-a^="D"]', (x) => x.map((e) => [e.dataset.a, e.textContent.replace(/[▾⏷]/g, '').trim()]).filter(([a]) => a !== 'D1'));
  expect.ok(shown.length >= 10 && shown.every(([, v]) => v === grp), 'các hàng đang hiện đều thuộc nhóm lọc: ' + JSON.stringify(shown.slice(0, 5)));
  await toSheet('Tổng hợp');
  expect.equal(await txt('D15'), E.filter_sum[grp], 'SUBTOTAL(109,…) chỉ cộng hàng đang hiện');
  expect.equal(await txt('D11'), E.cells['Tổng hợp'].D11, 'SUMIFS không đổi khi lọc');
  await toSheet('Giao dịch');
  await go('A1');
  await page.locator('.cells td[data-a="D1"] .flt-btn').click();
  await page.locator('.flt-pop .flt-list label:has-text("(Chọn tất cả)") input').check();
  await page.locator('.flt-pop .flt-foot button:has-text("OK")').click();
  await page.waitForTimeout(300);
  await toSheet('Tổng hợp');
  expect.equal(await txt('D15'), E.cells['Tổng hợp'].D15, 'bỏ lọc: SUBTOTAL cộng lại đủ');

  step('Sắp xếp Danh mục theo Đơn giá giảm dần (Z → A): tra cứu theo mã không đổi kết quả; Ctrl+Z trả thứ tự cũ');
  await toSheet('Danh mục');
  await go('A1');
  await page.locator('.cells td[data-a="D1"] .flt-btn').click();
  await page.locator('.flt-pop button:has-text("Sắp xếp Z → A")').click();
  await page.waitForTimeout(400);
  expect.equal(await txt('A2'), E.sort.A2, 'mã có đơn giá lớn nhất lên đầu');
  expect.equal(await txt('D2'), E.sort.D2);
  await toSheet('Tổng hợp');
  expect.equal(await txt('D11'), E.cells['Tổng hợp'].D11, 'VLOOKUP/INDEX-MATCH theo mã: tổng không đổi sau sắp xếp');
  await toSheet('Danh mục');
  await grid().focus();
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(300);
  expect.equal(await txt('A2'), 'SP001', 'Ctrl+Z trả thứ tự');

  step('Thay tất cả (Ctrl+H) tên sản phẩm "Gói" → "Bộ gói": báo số ô, cột Tên SP (VLOOKUP) ở Giao dịch đổi theo; Ctrl+Z');
  await go('B2'); await grid().focus();
  await page.keyboard.press('ControlOrMeta+h');
  const dlg = page.locator('.dlg[aria-label="Tìm và Thay thế"]');
  await dlg.waitFor();
  await page.locator('#fr-what').fill(E.replace.find);
  await page.locator('#fr-repl').fill(E.replace.repl);
  await dlg.locator('button:text-is("Thay tất cả")').click();
  expect.ok((await dlg.innerText()).includes(`Đã thay ${E.replace.count} ô`), 'báo số ô đã thay: ' + (await dlg.innerText()).slice(0, 200));
  await dlg.locator('button:text-is("Đóng")').click();
  await toSheet('Giao dịch');
  await go(E.replace.gd_addr);
  expect.equal(await txt(E.replace.gd_addr), E.replace.gd_text, 'VLOOKUP trả tên mới');
  await toSheet('Danh mục'); await grid().focus();
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(300);
  await toSheet('Giao dịch');
  expect.equal(await txt(E.replace.gd_addr), E.cells['Giao dịch'][E.replace.gd_addr] ?? (await txt(E.replace.gd_addr)), 'Ctrl+Z');
  expect.ok(!(await txt(E.replace.gd_addr)).includes('Bộ gói'), 'Ctrl+Z trả tên cũ');

  step('Chèn cả hàng giữa Danh mục (Ctrl++): tên vùng DanhMuc và vùng INDEX/MATCH giãn theo, kết quả tra cứu không đổi; Ctrl+Z');
  await toSheet('Danh mục');
  await go('A50'); await grid().focus();
  await page.keyboard.press('ControlOrMeta+Shift+Equal');
  await page.locator('.dlg label:has-text("Cả hàng") input').check();
  await page.locator('.dlg button:text-is("OK")').click();
  await page.waitForTimeout(300);
  expect.equal(await txt('A50'), '', 'hàng trống mới ở 50');
  expect.equal(await txt('A51'), E.cells['Danh mục'].A51 ?? 'SP049');
  await toSheet('Tổng hợp');
  expect.equal(await txt('D11'), E.cells['Tổng hợp'].D11, 'tổng không đổi sau khi chèn hàng ở Danh mục');
  await cmpCells('Giao dịch', Object.fromEntries(Object.entries(E.cells['Giao dịch']).filter(([a]) => /^[CDF]/.test(a))), 'tra cứu sau khi chèn hàng');
  await toSheet('Danh mục'); await grid().focus();
  await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(300);
  expect.equal(await txt('A50'), 'SP049', 'Ctrl+Z bỏ hàng chèn');

  step('Gõ giao dịch mới ngay dưới bảng: bảng tự giãn, cột tính toán tự điền công thức (như Excel); tổng số giao dịch +1');
  await toSheet('Giao dịch');
  const ar = E.append.row;
  await go(`B${ar}`);
  await page.keyboard.type(E.append.sp); await page.keyboard.press('Tab');
  await page.waitForTimeout(150);
  await go(`E${ar}`);
  await page.keyboard.type(String(E.append.sl)); await page.keyboard.press('Enter');
  await page.waitForTimeout(300);
  expect.equal(await txt(`C${ar}`), E.append.C, 'Tên SP tự điền (cột tính toán VLOOKUP)');
  expect.equal(await txt(`G${ar}`), E.append.G, 'Thành tiền tự điền');
  await toSheet('Tổng hợp');
  expect.equal(await txt('B11'), E.append.n_total, 'COUNTIFS trên cột bảng tính cả hàng mới');
  await toSheet('Giao dịch'); await grid().focus();
  for (let i = 0; i < 6 && (await txt(`B${ar}`)) !== ''; i++) { await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(250); }
  expect.equal(await txt(`B${ar}`), '', 'Ctrl+Z bỏ giao dịch thêm');
  await toSheet('Tổng hợp');
  expect.equal(await txt('B11'), E.cells['Tổng hợp'].B11);

  step(`  (thời gian: mở ${openMs} ms, Ctrl+↓/Ctrl+End ${navMs} ms, sửa một ô ${editMs} ms)`);

  step('Lưu (Ctrl+S): giữ bảng, tên vùng, cố định ngăn, gộp ô, lọc, định dạng có điều kiện, xác thực, nhận xét, liên kết, biểu đồ, thiết lập trang, nhóm hàng, công thức gốc');
  await grid().focus();
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(dir, 'big-saved.xlsx'); await dl.saveAs(saved);
  const a = xlsxInfo(f), b = xlsxInfo(saved);
  for (const k of Object.keys(a)) if (k !== 'active') expect.deepEqual(b[k], a[k], 'tệp lưu: ' + k);
  // LibreOffice tính lại tệp đã lưu → đúng giá trị như tệp gốc
  const lo = execFileSync('python3', ['-I', '-c', `
import sys, subprocess, tempfile, os, json
from openpyxl import load_workbook
tmp = tempfile.mkdtemp()
subprocess.run(['soffice', '-env:UserInstallation=file:///tmp/lo-bigbook-e2e', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', tmp, sys.argv[1]], capture_output=True, timeout=600)
wb = load_workbook(os.path.join(tmp, os.path.basename(sys.argv[1])), data_only=True)
t = wb['Tổng hợp']; m = wb['Theo tháng']
print(json.dumps({'D11': t['D11'].value, 'B11': t['B11'].value, 'E11': t['E11'].value, 'G14': m['G14'].value}))`, saved], { maxBuffer: 64 << 20 }).toString();
  const L = JSON.parse(lo);
  const n2 = (s) => +String(s).replace(/\./g, '');
  expect.equal(Math.round(L.D11), n2(E.cells['Tổng hợp'].D11), 'LibreOffice tính lại tệp đã lưu: doanh thu');
  expect.equal(Math.round(L.E11), n2(E.cells['Tổng hợp'].E11), 'LibreOffice: thực thu');
  expect.equal(Math.round(L.B11), n2(E.cells['Tổng hợp'].B11), 'LibreOffice: số giao dịch');
  expect.equal(Math.round(L.G14), n2(E.cells['Theo tháng'].G14), 'LibreOffice: tổng theo tháng');

  step('Mở lại tệp đã lưu: giá trị như tệp gốc');
  await page.click('.doc-tab.home');
  const [ch2] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch2.setFiles(saved);
  await page.waitForSelector('.doc-tab:has-text("big-saved.xlsx")');
  await page.waitForFunction(() => /BÁO CÁO TỔNG HỢP/.test(document.querySelector('.cells:not([hidden])')?.textContent ?? '') || document.querySelectorAll('.cells').length > 0, null, { timeout: 60000 });
  await cmpCells('Tổng hợp', E.cells['Tổng hợp'], 'mở lại: Tổng hợp');
  await cmpCells('Theo tháng', E.cells['Theo tháng'], 'mở lại: Theo tháng');
  expect.equal(errors.length, 0, 'lỗi trang: ' + errors.slice(0, 3).join(' | '));
};
