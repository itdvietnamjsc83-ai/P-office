/* 31/12/2026 (hai nút trước đây ghi "P2"): Hiệu ứng tô chuyển màu của ô (đọc, hiện, in, sửa, lưu) và Gộp kiểu ô từ sổ đang mở ở thẻ khác, cửa sổ khác, từ tệp. */
const { sheetKit } = require('./lib/sheet.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const K = sheetKit({ page, out }), { go, tab, rb, mi, cell } = K;
  const a = K.make('to-mau.xlsx', `from openpyxl.styles import GradientFill,PatternFill
s['A1']='Ngang'; s['A1'].fill=GradientFill(degree=90,stop=('FFFFFF','217346'))
s['A2']='Tâm'; s['A2'].fill=GradientFill(type='path',left=.5,right=.5,top=.5,bottom=.5,stop=('FF0000','FFFF00'))
s['A3']='Sọc'; s['A3'].fill=PatternFill('darkUp',fgColor='0000FF',bgColor='FFFF00')
s['B1']='x'`);
  const styl = (name, extra) => K.make(name, `from openpyxl.styles import NamedStyle,Font,PatternFill
n=NamedStyle(name='Nhấn mạnh'); n.font=Font(name='Calibri',size=11,bold=True,color='FF0000'); w.add_named_style(n); s['A1']='x'; s['A1'].style='Nhấn mạnh'
${extra}`);
  const b = styl('so-kieu.xlsx', `m=NamedStyle(name='Riêng B'); m.fill=PatternFill('solid',fgColor='00FF00'); w.add_named_style(m); s['A2']='y'; s['A2'].style='Riêng B'`);
  const bg = (x) => cell(x).evaluate((e) => getComputedStyle(e).backgroundImage);
  await page.goto(baseURL); await K.open(a);

  step('Tệp có tô chuyển màu: hiện đúng trên lưới');
  expect.ok(/linear-gradient\((180deg, )?rgb\(255, 255, 255\) 0%, rgb\(33, 115, 70\) 100%\)/.test(await bg('A1')), await bg('A1')); expect.ok(/svg/.test(await bg('A2')));

  step('Định dạng ô › Tô màu › Hiệu ứng tô…: chéo xuống, biến thể 3 màu; sau đó đổi A2 thành từ góc');
  const fx = async (x, kind, v) => { await go(x); await page.keyboard.press('Control+1'); await page.locator('.dlg [role=tab]:text-is("Tô màu")').click(); await page.click('.dlg button:text-is("Hiệu ứng tô…")'); const d = page.locator('.dlg[aria-label="Hiệu ứng tô"]'); await d.waitFor();
    await d.locator(`label:has-text("${kind}") input`).check(); await d.locator(`button[aria-label="Biến thể ${v}"]`).click(); return d; };
  { const d = await fx('B2:B3', 'Chéo xuống', 3); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-fx.png' }); await d.locator('button:text-is("OK")').click(); await page.locator('.dlg button:text-is("OK")').click(); await d.waitFor({ state: 'detached' }); }
  expect.ok(/to left bottom|to bottom left/.test(await bg('B3')), await bg('B3'));
  { const d = await fx('A2', 'Từ góc', 4); expect.equal(await d.locator('.fe-vars button').count(), 4); await d.locator('label:has-text("Từ tâm") input').check(); expect.equal(await d.locator('.fe-vars button').count(), 2); await d.locator('label:has-text("Từ góc") input').check(); await d.locator('button[aria-label="Biến thể 4"]').click(); await d.locator('button:text-is("OK")').click(); await page.locator('.dlg button:text-is("OK")').click(); }
  step('Chọn màu nền thường thì bỏ tô chuyển màu; Hoàn tác thì có lại');
  await go('B3'); await tab('Trang đầu'); await page.locator('.ribbon button[aria-label="Màu nền"]:visible, .ribbon button[title^="Màu nền"]:visible').first().click(); await page.waitForTimeout(150); expect.equal(await bg('B3'), 'none');
  await page.keyboard.press('Control+z'); await page.waitForTimeout(150); expect.ok(/gradient/.test(await bg('B3')));

  step('Bản in có đủ tô chuyển màu và mẫu tô');
  await page.keyboard.press('Control+p'); await page.waitForSelector('.print-page .big-print'); await page.evaluate(() => { window.__poPrint = undefined; }); await page.click('.print-page .big-print'); await page.waitForFunction(() => !!window.__poPrint);
  const pr = await page.evaluate(() => { const d = document.createElement('div'); d.innerHTML = window.__poPrint.html; return [...d.querySelectorAll('td')].filter((t) => /^(Ngang|Tâm|Sọc)$/.test(t.textContent.trim())).map((t) => t.style.backgroundImage.slice(0, 30)); });
  expect.equal(pr.length, 3); expect.ok(/^linear/.test(pr[0]) && /^url/.test(pr[1]) && /^url/.test(pr[2]), pr.join('|')); await page.keyboard.press('Escape'); await page.waitForTimeout(200);
  step('Lưu rồi đọc lại bằng openpyxl');
  const f = await K.save('to-mau-luu.xlsx');
  expect.deepEqual(K.read(f, `g=lambda x:[s[x].fill.type,s[x].fill.degree,s[x].fill.left,s[x].fill.top,[q.color.rgb[2:] for q in s[x].fill.stop]]
print(json.dumps([g('A1'),g('A2'),g('B2')]))`), [['linear', 90, 0, 0, ['FFFFFF', '217346']], ['path', 0, 1, 1, ['FF0000', 'FFFF00']], ['linear', 135, 0, 0, ['FFFFFF', '217346', 'FFFFFF']]]);

  const gallery = async () => { await tab('Trang đầu'); await rb('Kiểu ô'); await page.waitForSelector('.pop-menu .pm-item.compact'); };
  const merge = async () => { await gallery(); await mi('Gộp kiểu từ sổ khác…').click(); const d = page.locator('.dlg[aria-label="Gộp kiểu"]'); await d.waitFor(); return d; };
  step('Chưa có sổ nào khác mở; mở sổ khác ở cửa sổ thứ hai thì có trong danh sách; gộp hai kiểu');
  { const d = await merge(); await d.locator('text=Không có sổ nào khác đang mở.').waitFor(); await d.locator('button:text-is("Hủy")').click(); }
  const p2 = await page.context().newPage(); await p2.goto(baseURL); await sheetKit({ page: p2, out }).open(b); await page.bringToFront();
  { const d = await merge(); await d.locator('[role=option]:has-text("so-kieu.xlsx")').waitFor(); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-gk.png' }); await d.locator('button:text-is("OK")').click(); await d.waitFor({ state: 'detached' }); }
  await go('B1'); await gallery(); await page.locator('.pop-menu .pm-item.compact[aria-label="Nhấn mạnh"]').click(); await page.waitForTimeout(150);
  const col = (x) => cell(x).evaluate((e) => getComputedStyle(e).color); expect.equal(await col('B1'), 'rgb(255, 0, 0)');
  await p2.close();
  step('Gộp từ tệp có kiểu trùng tên khác định dạng: hỏi trước; giữ thì không đổi, thay thì ô đang dùng đổi theo');
  const c = styl('so-kieu-2.xlsx', `n.font=Font(name='Calibri',size=11,color='0000FF')`).toString();
  const fromFile = async () => { const d = await merge(); const [ch] = await Promise.all([page.waitForEvent('filechooser'), d.locator('button:text-is("Chọn tệp khác…")').click()]); await ch.setFiles(c); await d.locator('li:text-is("Nhấn mạnh")').waitFor(); return d; };
  { const d = await fromFile(); await d.locator('button:text-is("Giữ kiểu hiện có")').click(); await page.waitForTimeout(150); expect.equal(await col('B1'), 'rgb(255, 0, 0)'); }
  { const d = await fromFile(); await d.locator('button:text-is("Thay bằng kiểu của sổ kia")').click(); await page.waitForTimeout(150); expect.equal(await col('B1'), 'rgb(0, 0, 255)'); }
  step('Lưu: kiểu gộp nằm trong tệp');
  const g = await K.save('to-mau-kieu.xlsx'); expect.deepEqual(K.read(g, `print(json.dumps([s['B1'].style,s['B1'].font.color.rgb[2:],'Riêng B' in b.named_styles]))`), ['Nhấn mạnh', '0000FF', true]);
};
