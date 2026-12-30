/* W-161, S-135 (31/12/2026): Cửa sổ mới – hai cửa sổ thật của cùng một tệp. Cửa sổ thứ hai hiện đúng kiểu, viền trang, đầu trang, số trang như cửa sổ gốc;
   sửa ở đâu cũng sang bên kia; Lưu ở cửa sổ thứ hai ra tệp đủ định dạng, cả hai cửa sổ cùng thành đã lưu; đóng một cửa sổ thì không hỏi, đóng cửa sổ cuối mới hỏi. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
const PY = (code, ...a) => execFileSync('python3', ['-I', '-c', code, ...a]).toString();
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host.act ', cx = page.context(), f = join(out, 'cua-so-moi.docx'), x = join(out, 'cua-so-moi.xlsx'), f2 = join(out, 'cua-so-moi-luu.docx'), x2 = join(out, 'cua-so-moi-luu.xlsx');
  PY(`import docx,sys
from docx.shared import Pt, RGBColor
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
d=docx.Document(); d.styles['Normal'].font.name='Times New Roman'; d.styles['Normal'].font.size=Pt(15); d.styles['Normal'].paragraph_format.line_spacing=1.7
h=d.styles['Heading 1']; h.font.size=Pt(27); h.font.color.rgb=RGBColor(0xC0,0,0)
s=d.styles.add_style('Kiểu Riêng',WD_STYLE_TYPE.PARAGRAPH); s.font.size=Pt(21); s.font.color.rgb=RGBColor(0,0x80,0)
d.sections[0].header.paragraphs[0].text='Đầu trang của tệp'
d.sections[0]._sectPr.append(parse_xml('<w:pgBorders %s><w:top w:val="single" w:sz="12" w:space="24" w:color="FF0000"/><w:left w:val="single" w:sz="12" w:space="24" w:color="FF0000"/><w:bottom w:val="single" w:sz="12" w:space="24" w:color="FF0000"/><w:right w:val="single" w:sz="12" w:space="24" w:color="FF0000"/></w:pgBorders>'%nsdecls('w')))
for c in range(1,9):
    d.add_heading('Chương %d'%c,1); d.add_paragraph('Đoạn kiểu riêng %d'%c,style='Kiểu Riêng')
    for k in range(8): d.add_paragraph('Đoạn %d.%d '%(c,k)+'nội dung thử cửa sổ mới của tài liệu nhiều trang. '*5)
d.save(sys.argv[1])`, f);
  PY(`import openpyxl,sys
from openpyxl.styles import Font
b=openpyxl.Workbook(); s=b.active; s.title='Số liệu'; s['A1']='Tổng'; s['A1'].font=Font(size=20,bold=True); s['B1']='=SUM(B2:B4)'
for i in range(2,5): s['B%d'%i]=i*10
t=b.create_sheet('Trang hai'); t['A1']="='Số liệu'!B1*2"; b.properties.title='Sổ gốc'; b.save(sys.argv[1])`, x);
  const open = async (p, file, sel) => { await p.goto(baseURL); const [c] = await Promise.all([p.waitForEvent('filechooser'), p.click('button.launch.open')]); await c.setFiles(file); await p.waitForSelector(H + sel); await p.waitForTimeout(1200); };
  const twin = async (p, sel) => { await p.locator(H + 'nav.tabs button.tab:text-is("Xem")').click(); const [w] = await Promise.all([cx.waitForEvent('page'), p.locator(H + '.ribbon button').filter({ hasText: /^\s*Cửa sổ mới\s*$/ }).first().click()]); w.on('pageerror', (e) => { throw e; }); await w.addInitScript(() => { delete window.showSaveFilePicker; }); await w.waitForSelector(H + sel); await w.waitForTimeout(1500); return w; };
  const mark = (p) => p.locator('.doc-tab.on:has-text("•")').count();
  await page.addInitScript(() => { delete window.showSaveFilePicker; });

  step('Writer: cửa sổ thứ hai có cùng kiểu chữ, viền trang, đầu trang, số trang');
  await open(page, f, '.body-ed');
  const look = (p) => p.evaluate((H) => { const ed = document.querySelector(H + '.body-ed'), g = (t) => { const e = [...ed.children].find((x) => x.textContent.startsWith(t)), c = getComputedStyle(e); return [c.fontFamily, c.fontSize, c.color, c.lineHeight, c.marginTop, c.marginBottom].join('|'); };
    return { h: g('Chương 1'), s: g('Đoạn kiểu riêng 1'), p: g('Đoạn 1.0'), pages: document.querySelector(H + '.statusbar .st-left').textContent.match(/Trang 1 \/ (\d+)/)?.[1], hdr: document.querySelector(H + '.sheet')?.closest('.body-sec')?.textContent.includes('Đầu trang của tệp'), bd: document.querySelectorAll(H + '.page-border, ' + H + '.pg-border').length }; }, H);
  const a = await look(page), w = await twin(page, '.body-ed'), b = await look(w); expect.deepEqual(b, a); expect.ok(+a.pages > 3, JSON.stringify(a)); expect.equal(await mark(w), 0, 'cửa sổ mới chưa sửa gì: không báo chưa lưu'); expect.equal(await mark(page), 0);

  step('Writer: gõ ở cửa sổ hai, cửa sổ gốc có theo; cả hai báo chưa lưu');
  const text = (p) => p.$eval(H + '.body-ed', (e) => e.textContent), leave = async (p) => { await p.evaluate(() => { document.activeElement?.blur(); window.dispatchEvent(new Event('blur')); }); };
  await leave(page); await w.bringToFront(); await w.click(H + '.body-ed p'); await w.keyboard.press('End'); await w.keyboard.type(' HAI'); await w.waitForTimeout(1200);
  expect.ok((await text(page)).includes(' HAI')); expect.equal(await mark(w), 1); expect.equal(await mark(page), 1);
  step('Writer: gõ tiếp ở cửa sổ gốc, rồi sang cửa sổ kia: không cửa sổ nào mất chữ');
  await leave(w); await page.bringToFront(); await page.click(H + '.body-ed p'); await page.keyboard.press('End'); await page.keyboard.type(' MỘT'); await page.waitForTimeout(900); await page.keyboard.type(' BA'); await page.waitForTimeout(1200); await leave(page); await page.waitForTimeout(300);
  for (const p of [page, w]) expect.ok(/ HAI MỘT BA/.test(await text(p)), 'chữ của cả hai cửa sổ');

  step('Writer: Lưu ở cửa sổ hai: tệp đủ kiểu, đầu trang, viền trang; cả hai cửa sổ thành đã lưu');
  { await w.bringToFront(); await w.click(H + '.body-ed p'); const [d] = await Promise.all([w.waitForEvent('download'), w.keyboard.press('ControlOrMeta+s')]); expect.equal(d.suggestedFilename(), 'cua-so-moi.docx'); await d.saveAs(f2); await w.waitForTimeout(700); }
  const chk = JSON.parse(PY(`import docx,sys,json
d=docx.Document(sys.argv[1]); s=d.styles; q=[p for p in d.paragraphs if p.text.startswith('Đoạn kiểu riêng')][0]
print(json.dumps([s['Normal'].font.size.pt,s['Normal'].font.name,s['Heading 1'].font.size.pt,str(s['Heading 1'].font.color.rgb),q.style.name,q.style.font.size.pt,d.sections[0].header.paragraphs[0].text,'pgBorders' in d.sections[0]._sectPr.xml,any(' HAI MỘT BA' in p.text for p in d.paragraphs)]))`, f2));
  expect.deepEqual(chk, [15, 'Times New Roman', 27, 'C00000', 'Kiểu Riêng', 21, 'Đầu trang của tệp', true, true]); expect.equal(await mark(w), 0); expect.equal(await mark(page), 0, 'cửa sổ gốc cũng đã lưu');

  step('Writer: còn cửa sổ kia thì đóng tab không hỏi; cửa sổ cuối cùng mới hỏi lưu');
  await w.keyboard.type('Z'); await w.waitForTimeout(1000); expect.equal(await mark(page), 1);
  await w.locator('.doc-tab.on .dt-x').click(); await w.waitForFunction(() => !document.querySelector('.doc-tab:not(.home)')); expect.equal(await w.locator('.dlg').count(), 0); await w.close();
  await page.bringToFront(); await page.locator('.doc-tab.on .dt-x').click(); await page.waitForSelector('.dlg button:has-text("Không lưu")'); await page.click('.dlg button:has-text("Hủy")'); expect.ok((await text(page)).includes('Z'));

  step('Sheet: cửa sổ hai cùng sổ, sửa hai chiều, công thức sang trang khác tính đúng');
  await page.addInitScript(() => { delete window.showSaveFilePicker; }); page.on('dialog', (d) => d.accept().catch(() => 0)); await open(page, x, '.cells');
  const go = async (p, a) => { const n = p.locator(H + 'input.namebox').first(); await n.click(); await n.fill(a); await n.press('Enter'); };
  const s2 = await twin(page, '.cells'); expect.equal(await mark(s2), 0);
  await s2.bringToFront(); await s2.keyboard.press('ArrowDown'); await s2.waitForTimeout(150); expect.equal(await s2.locator(H + 'input.namebox').first().inputValue(), 'A2', 'cửa sổ vừa mở: phím mũi tên dùng được ngay, không phải bấm vào ô trước');
  await go(s2, 'B2'); await s2.keyboard.type('100'); await s2.keyboard.press('Enter'); await s2.waitForTimeout(500);
  const fx = async (p, a) => { await go(p, a); await p.waitForTimeout(120); return p.evaluate((H) => { const t = document.querySelector(H + '.cells td.focus'); return t?.innerText.trim(); }, H); };
  expect.equal(await fx(page, 'B1'), '170'); expect.equal(await mark(page), 1); expect.equal(await mark(s2), 1);
  step('Sheet: Lưu ở cửa sổ hai: tệp đủ hai trang, công thức, phông, thuộc tính; hai cửa sổ cùng đã lưu; đóng một cửa sổ không hỏi');
  { await s2.bringToFront(); const [d] = await Promise.all([s2.waitForEvent('download'), s2.keyboard.press('ControlOrMeta+s')]); expect.equal(d.suggestedFilename(), 'cua-so-moi.xlsx'); await d.saveAs(x2); await s2.waitForTimeout(600); }
  expect.deepEqual(JSON.parse(PY(`import openpyxl,sys,json
b=openpyxl.load_workbook(sys.argv[1]); s=b['Số liệu']; print(json.dumps([b.sheetnames,s['B1'].value,s['B2'].value,s['A1'].font.sz,b['Trang hai']['A1'].value,b.properties.title]))`, x2)), [['Số liệu', 'Trang hai'], '=SUM(B2:B4)', 100, 20, "='Số liệu'!B1*2", 'Sổ gốc']);
  expect.equal(await mark(s2), 0); expect.equal(await mark(page), 0);
  await go(page, 'D1'); await page.keyboard.type('5'); await page.keyboard.press('Enter'); await page.waitForTimeout(400); expect.equal(await mark(s2), 1);
  await page.locator('.doc-tab.on .dt-x').click(); await page.waitForFunction(() => !document.querySelector('.doc-tab:not(.home)')); expect.equal(await page.locator('.dlg').count(), 0);
  await s2.locator('.doc-tab.on .dt-x').click(); await s2.waitForSelector('.dlg button:has-text("Không lưu")'); await s2.close();
};
