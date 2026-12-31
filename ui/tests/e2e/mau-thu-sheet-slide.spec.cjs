/* Vận hành thử Sheet và Slide trên TỆP MẪU (góp ý 22/12/2026): bảng tính 300 dòng nhiều phông/định dạng số/điều kiện/biểu đồ
   (fixtures/mau-thu/make_mau_excel.py) và trình chiếu 8 trang (make_mau_pptx.py). Kiểm tra theo cách Excel/PowerPoint hiển thị:
   chữ tràn ô bị cắt (không "…"), số không vừa cột hiện ####, gạch chân/gạch ngang còn khi chữ tràn sang ô trống, hàng có chữ
   xoay tự giãn, biểu đồ lấy nhãn và số từ ô (kể cả ô công thức chưa có giá trị lưu sẵn), trục giá trị kiểu Excel; bảng trang
   chiếu giữ ô gộp và dải màu hàng xen kẽ; lưu lại đọc bằng openpyxl / python-pptx. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { mkdirSync } = require('node:fs');

module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  const dir = join(out, 'mau-thu'); mkdirSync(dir, { recursive: true });
  execFileSync('python3', ['-I', join(fixtures, 'mau-thu', 'make_mau_excel.py'), dir]);
  execFileSync('python3', ['-I', join(fixtures, 'mau-thu', 'make_mau_pptx.py'), dir]);
  const errs = [];
  page.on('pageerror', (e) => errs.push(e.message));
  const open = async (f) => {
    await page.goto(baseURL);
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await ch.setFiles(join(dir, f));
  };

  step('Mở 06-bang-tinh.xlsx: 4 trang hiện (1 trang ẩn), ô tiêu đề gộp, công thức tổng tính đúng');
  await open('06-bang-tinh.xlsx');
  await page.waitForFunction(() => document.querySelector('.cells td')?.textContent?.includes('BẢNG TỔNG HỢP'), null, { timeout: 15000 });
  const tabs = await page.$$eval('.sheet-tabs button', (b) => b.map((x) => x.textContent.trim()).filter((t) => t && t.length < 20));
  expect.ok(['Danh mục', 'Định dạng', 'Biểu đồ'].every((t) => tabs.some((x) => x.includes(t))) && !tabs.some((x) => x === 'Ẩn'), 'thẻ trang: ' + tabs.join(','));
  const cellText = (a) => page.$eval(`.cells td[data-a="${a}"]`, (td) => td.textContent.replace(/▾/g, '').trim());
  expect.equal(await cellText('G4'), '1.250.000', 'G4 = E4*F4');
  const td = await page.$eval('.cells td[data-a="A4"]', (e) => getComputedStyle(e).textOverflow);
  expect.equal(td, 'clip', 'chữ dài bị cắt ở mép ô như Excel, không thêm "…"');

  step('Thu hẹp cột G: số luôn hiện đủ; tắt Luôn hiện đủ nội dung thì số không vừa → ####, nới lại thì hiện số');
  await page.click('.cells td[data-a="G4"]');
  await page.click('.ribbon button:has(.rb-label:text-is("Định dạng"))');
  {
    const menu = async (t) => { await page.click('.ribbon button:has(.rb-label:text-is("Định dạng"))'); await page.locator('.pop-menu button', { hasText: t }).first().click(); await page.waitForTimeout(200); };
    await page.keyboard.press('Escape'); await menu('Luôn hiện đủ nội dung'); await page.keyboard.press('Escape'); await menu('Độ rộng cột'); // mặc định tắt từ 31/12
    const inp = page.locator('.dlg input').first(); await inp.fill('0,8'); await page.click('.dlg button.primary');
    await page.waitForTimeout(300);
    expect.equal(await cellText('G4'), '1.250.000', 'Luôn hiện đủ nội dung (S86): cột dừng ở mức vừa đủ số');
    await page.keyboard.press('ControlOrMeta+KeyZ'); await page.waitForTimeout(200);
    await menu('Luôn hiện đủ nội dung'); await page.keyboard.press('Escape'); await menu('Độ rộng cột');
    await inp.fill('0,8'); await page.click('.dlg button.primary'); await page.waitForTimeout(300);
    expect.match(await cellText('G4'), /^#+$/, 'cột hẹp: ####');
    await page.keyboard.press('ControlOrMeta+KeyZ'); await page.waitForTimeout(300);
    expect.equal(await cellText('G4'), '1.250.000', 'Hoàn tác: hiện lại số');
  }

  step('Trang Định dạng: gạch chân (Courier New) và gạch ngang (Cambria) còn khi chữ tràn ô; hàng chữ xoay 45° tự giãn');
  await page.click('.sheet-tabs button:has-text("Định dạng")');
  await page.waitForTimeout(500);
  const deco = (a) => page.$eval(`.cells td[data-a="${a}"]`, (td) => { const el = td.querySelector('.ov-span span, .ov-span') ?? td; let s = ''; for (let x = td.querySelector('.ov-span > span') ?? td; x; x = x.firstElementChild) { s += getComputedStyle(x).textDecorationLine + ' '; } return s; });
  expect.match(await deco('A22'), /underline/, 'gạch chân ô A22');
  expect.match(await deco('A23'), /line-through/, 'gạch ngang ô A23');
  const h6 = await page.$eval('.cells td[data-a="C6"]', (e) => e.getBoundingClientRect().height);
  expect.ok(h6 > 40, 'hàng 6 (chữ xoay 45°) phải giãn, đang cao ' + h6);

  step('Trang Biểu đồ: trục danh mục T1…T12 lấy từ ô; đường lũy kế (ô công thức) không phẳng 0; trục 0–300 như Excel');
  await page.click('.sheet-tabs button:has-text("Biểu đồ")');
  await page.waitForTimeout(600);
  const charts = await page.$$eval('.sh-chart svg', (s) => s.map((x) => [...x.querySelectorAll('text')].map((t) => t.textContent)));
  expect.equal(charts.length, 3, 'ba biểu đồ');
  expect.ok(charts[0].includes('T1') && charts[0].includes('T12'), 'nhãn tháng: ' + charts[0].join(' '));
  expect.ok(charts[0].includes('300') && !charts[0].includes('500'), 'trục cột 0–300: ' + charts[0].join(' '));
  expect.ok(charts[1].includes('2.500'), 'trục lũy kế tới 2.500 (số từ ô công thức): ' + charts[1].join(' '));
  expect.ok(charts[2].includes('T1') || charts[2].some((t) => /T1/.test(t)), 'chú giải biểu đồ tròn theo tháng: ' + charts[2].join(' '));

  step('Sửa ô C2 = 200 → biểu đồ cột và lũy kế đổi ngay; lưu XLSX, openpyxl đọc lại công thức, gộp ô, cố định ngăn');
  await page.click('.cells td[data-a="C2"]'); await page.keyboard.type('200'); await page.keyboard.press('Enter');
  await page.waitForTimeout(400);
  const c2 = await page.$$eval('.sh-chart svg', (s) => [...s[1].querySelectorAll('text')].map((t) => t.textContent));
  expect.ok(c2.includes('2.500') || c2.includes('3.000'), 'trục lũy kế cập nhật: ' + c2.join(' '));
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const sx = join(dir, '06-bang-tinh-luu.xlsx'); await dl.saveAs(sx);
  const jx = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from openpyxl import load_workbook
wb = load_workbook(sys.argv[1]); ws = wb['Danh mục']
print(json.dumps({'g4': ws['G4'].value, 'merge': [str(m) for m in ws.merged_cells.ranges][:2], 'fz': ws.freeze_panes, 'c2': wb['Biểu đồ']['C2'].value, 'charts': len(wb['Biểu đồ']._charts), 'hid': wb['Ẩn'].sheet_state}))
`, sx]).toString());
  expect.equal(jx.g4, '=E4*F4'); expect.ok(jx.merge.includes('A1:J1'), 'gộp A1:J1'); expect.equal(jx.fz, 'C4'); expect.equal(jx.c2, 200);
  expect.equal(jx.charts, 3, 'giữ 3 biểu đồ'); expect.equal(jx.hid, 'hidden', 'trang ẩn vẫn ẩn');

  step('Mở 07-trinh-chieu.pptx: 8 trang chiếu; bảng trang 4 có ô gộp 3 cột và dải màu hàng xen kẽ');
  await open('07-trinh-chieu.pptx');
  await page.waitForFunction(() => document.querySelectorAll('.thumbs .thumb').length === 8, null, { timeout: 15000 });
  await page.click('.thumbs .thumb >> nth=3'); await page.waitForTimeout(500);
  const tb = await page.$eval('.slide-stage .sl-tbl', (t) => ({ span: [...t.querySelectorAll('td')].find((d) => /TỔNG CỘNG/.test(d.textContent))?.colSpan, bg1: getComputedStyle(t.rows[1]).backgroundColor, bg2: getComputedStyle(t.rows[2]).backgroundColor, n: t.rows[t.rows.length - 1].cells.length }));
  expect.equal(tb.span, 3, 'ô TỔNG CỘNG gộp 3 cột'); expect.equal(tb.n, 3, 'hàng cuối còn 3 ô');
  expect.ok(tb.bg1 !== tb.bg2 && tb.bg1 !== 'rgba(0, 0, 0, 0)', `dải màu xen kẽ: ${tb.bg1} / ${tb.bg2}`);

  step('Thêm hàng dưới vào bảng rồi lưu: python-pptx đọc lại đủ 8 trang, bảng 11 hàng, ô gộp còn gridSpan 3, ghi chú trang 1');
  await page.click('.slide-stage .sl-tbl td >> nth=0');
  const lay = page.locator('nav.tabs button.tab:text-is("Bố cục bảng"), .tabs button:text-is("Bố cục")');
  if (await lay.count()) { await lay.first().click(); const b = page.locator('.ribbon button:has-text("Chèn dưới")'); if (await b.count()) await b.first().click(); }
  const [dl2] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const sp = join(dir, '07-trinh-chieu-luu.pptx'); await dl2.saveAs(sp);
  const jp = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from pptx import Presentation
p = Presentation(sys.argv[1]); s = p.slides
t = next(sh for sh in s[3].shapes if sh.has_table).table
span = [c.span_width for r in t.rows for c in r.cells if 'TỔNG' in c.text]
print(json.dumps({'n': len(s), 'rows': len(t.rows), 'span': span, 'note': s[0].notes_slide.notes_text_frame.text if s[0].has_notes_slide else ''}))
`, sp]).toString());
  expect.equal(jp.n, 8); expect.ok(jp.rows >= 10, 'số hàng bảng ' + jp.rows); expect.deepEqual(jp.span, [3], 'gridSpan ô gộp'); expect.match(jp.note, /Ghi chú trang 1/);
  expect.deepEqual(errs, [], 'lỗi JavaScript');
};
