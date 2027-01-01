/* Ảnh trong đầu trang, chân trang của Sheet: chèn từ hộp Đầu trang và từ dạng xem Bố cục trang, Định dạng ảnh (cỡ, màu, đậm nhạt),
   màn hình và bản in giống nhau, nằm sau ô, lưu theo đúng cách của Excel (&G, legacyDrawingHF, VML), mở lại còn nguyên,
   không đụng tới ghi chú, bỏ ảnh thì sạch tệp. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path'), { writeFileSync } = require('node:fs');
const { sheetKit } = require('./lib/sheet.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const K = sheetKit({ page, out }), png = join(out, 'logo-hf.png');
  execFileSync('python3', ['-I', '-c', `import zlib,struct,sys
w,h=200,100
raw=b''.join(b'\\0'+bytes([200,30,30])*w for _ in range(h))
def ch(t,d): return struct.pack('>I',len(d))+t+d+struct.pack('>I',zlib.crc32(t+d))
open(sys.argv[1],'wb').write(b'\\x89PNG\\r\\n\\x1a\\n'+ch(b'IHDR',struct.pack('>IIBBBBB',w,h,8,2,0,0,0))+ch(b'IDAT',zlib.compress(raw))+ch(b'IEND',b''))`, png]);
  const zipOf = (f) => JSON.parse(execFileSync('python3', ['-I', '-c', `import zipfile,sys,json
z=zipfile.ZipFile(sys.argv[1]); o={}
for n in z.namelist(): o[n]=z.read(n).decode('utf8','replace') if n.endswith(('.xml','.rels','.vml')) else ''
print(json.dumps(o))`, f], { encoding: 'utf8', maxBuffer: 1e8 }));
  const choose = async (go) => { const [c] = await Promise.all([page.waitForEvent('filechooser'), go()]); await c.setFiles(png); };
  const D = '.dlg[aria-label="Đầu trang"]', F = '.dlg[aria-label="Định dạng ảnh"]';
  const inPrint = async () => {
    await page.keyboard.press('Control+p');
    await page.waitForFunction(() => [document, ...[...document.querySelectorAll('iframe')].map((f) => f.contentDocument).filter(Boolean)].some((d) => d.querySelector('.po-page .po-grid')));
    await page.waitForTimeout(300);
    const r = await page.evaluate(() => { for (const d of [document, ...[...document.querySelectorAll('iframe')].map((f) => f.contentDocument).filter(Boolean)]) { const p = d.querySelector('.pp-pages .po-page, .po-page:has(.po-grid)'); if (p) return [...p.querySelectorAll('.po-hfp img')].map((i) => ({ w: i.style.width, op: i.style.opacity, f: i.style.filter, z: getComputedStyle(i.parentElement).zIndex, top: i.parentElement.style.top, bottom: i.parentElement.style.bottom })); } return null; });
    if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-print.png' });
    await page.keyboard.press('Escape'); await page.waitForTimeout(200); return r;
  };
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  const f = K.make('hp0.xlsx', `from openpyxl.comments import Comment
for r in range(1,40): s.append(['Hàng %d'%r, r, r*2])
s['B2'].comment=Comment('Ghi chú thật','A')`);
  await K.open(f); await page.waitForFunction(() => [...document.querySelectorAll('td[data-a="A1"]')].some((t) => t.textContent.includes('Hàng 1')));

  step('Hộp Đầu trang: Chèn ảnh vào phần giữa, có mã &[Ảnh] và ảnh trong ô xem trước');
  await K.tab('Bố cục trang'); await page.locator(K.H + '.ribbon .rb-launch, ' + K.H + '.ribbon [class*=launch]').first().click();
  await page.click('.dlg [role="tab"]:has-text("Đầu trang"), .dlg button:has-text("Đầu trang/Chân trang")'); await page.click('.dlg button:has-text("Đầu trang tùy chỉnh")');
  await page.waitForSelector(D); const ta = page.locator(`${D} textarea`); await ta.nth(1).click(); await page.keyboard.type('CÔNG TY');
  expect.ok(await page.locator(`${D} button:text-is("Định dạng ảnh…")`).isDisabled());
  await choose(() => page.click(`${D} button[aria-label="Chèn ảnh"]`));
  await page.waitForSelector(`${D} .hfc-prev img`); expect.equal(await ta.nth(1).inputValue(), 'CÔNG TY&[Ảnh]');

  step('Định dạng ảnh: nhập Rộng 10 cm thì Cao theo tỉ lệ, đậm nhạt 30%');
  await page.click(`${D} button:text-is("Định dạng ảnh…")`); await page.waitForSelector(F);
  expect.equal(await page.inputValue(`${F} input[aria-label="Rộng"]`), '5,29');
  await page.fill(`${F} input[aria-label="Rộng"]`, '10'); await page.locator(`${F} input[aria-label="Rộng"]`).blur();
  expect.equal(await page.inputValue(`${F} input[aria-label="Cao"]`), '5,00');
  await page.locator(`${F} input[type=range]`).fill('30');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-dlg.png' });
  await page.click(`${F} button:text-is("OK")`); await page.click(`${D} button:text-is("OK")`); await page.click('.dlg button:text-is("OK")');

  step('Bố cục trang: ảnh hiện sau ô; chèn thêm ảnh vào chân trang bằng thẻ Đầu trang & Chân trang');
  await K.tab('Chèn'); await K.rb('Đầu trang & Chân trang'); await page.waitForSelector(K.H + '.sp-body .po-hfp img');
  await page.locator(K.H + '.sp-footer .sp-hf-sec').nth(2).click(); await page.waitForSelector(K.H + '.sp-hf-ed');
  await choose(() => K.rb('Ảnh')); await page.waitForFunction((h) => document.querySelector(h + '.sp-hf-ed')?.value === '&[Ảnh]', K.H);
  await K.rb('Định dạng ảnh'); await page.waitForSelector(F); await page.selectOption(`${F} select`, 'gray'); await page.click(`${F} button:text-is("OK")`);
  await page.waitForFunction((h) => document.querySelector(h + '.sp-body')?.querySelectorAll('.po-hfp img').length === 2, K.H);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-layout.png' });

  step('Bản in có đúng hai ảnh đó, cùng cỡ, cùng đậm nhạt, nằm sau ô');
  const want = [{ w: '283.46pt', op: '0.3', z: '-1' }, { w: '150pt', op: '1', z: '-1' }];
  let r = await inPrint(); expect.deepEqual(r.map(({ w, op, z }) => ({ w, op, z })), want); expect.ok(r[1].f.includes('grayscale') && r[1].bottom === '1.27cm', JSON.stringify(r));

  step('Lưu: mã &G, legacyDrawingHF, VML riêng với phần ghi chú');
  const s1 = await K.save('hp1.xlsx'), z = zipOf(s1), sh = z['xl/worksheets/sheet1.xml'];
  expect.ok(/<oddHeader>&amp;CCÔNG TY&amp;G<\/oddHeader>/.test(sh) && /<oddFooter>&amp;R&amp;G<\/oddFooter>/.test(sh), /<headerFooter.*<\/headerFooter>/.exec(sh)?.[0]);
  expect.ok(/<legacyDrawing [^>]*\/><legacyDrawingHF r:id="[^"]+"\/>/.test(sh), sh.slice(-500));
  const vml = Object.entries(z).filter(([n]) => n.endsWith('.vml')); expect.equal(vml.length, 2);
  const hv = vml.find(([, t]) => t.includes('imagedata'))[1]; expect.ok(/id="CH"/.test(hv) && /gain="19661f" blacklevel="22938f"/.test(hv) && /id="RF"[\s\S]*grayscale="t"/.test(hv), hv);
  expect.equal(Object.keys(z).filter((n) => n.startsWith('xl/media/')).length, 1, 'hai phần dùng chung một tệp ảnh');
  expect.equal(K.read(s1, `print(json.dumps(s['B2'].comment.text))`), 'Ghi chú thật');

  step('Mở lại: ảnh còn nguyên; sửa một ô rồi lưu thì phần VML của ảnh giữ y nguyên');
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td'); await K.open(s1);
  await page.waitForSelector(K.H + '.sp-body .po-hfp img'); await K.tab('Xem'); await K.rb('Thường'); await K.cell('A1').waitFor();
  r = await inPrint(); expect.deepEqual(r.map(({ w, op, z }) => ({ w, op, z })), want);
  await K.type('D1', 'thêm'); const z2 = zipOf(await K.save('hp2.xlsx')); expect.equal(Object.values(z2).filter((t) => t === hv).length, 1);

  step('Bỏ ảnh chân trang: chỉ còn ảnh đầu trang; bỏ nốt thì tệp không còn ảnh, ghi chú vẫn còn');
  await K.tab('Chèn'); await K.rb('Đầu trang & Chân trang'); await page.waitForSelector(K.H + '.sp-body .po-hfp img');
  await page.locator(K.H + '.sp-footer .sp-hf-sec').nth(2).click(); await K.rb('Bỏ ảnh'); await page.waitForFunction((h) => document.querySelector(h + '.sp-body').querySelectorAll('.po-hfp img').length === 1, K.H);
  await page.locator(K.H + '.sp-header .sp-hf-sec').nth(1).click(); await K.rb('Bỏ ảnh'); await page.waitForFunction((h) => !document.querySelector(h + '.sp-body .po-hfp img'), K.H);
  await K.rb('Đóng đầu trang & chân trang');
  const s3 = await K.save('hp3.xlsx'), z3 = zipOf(s3); expect.ok(!/legacyDrawingHF/.test(z3['xl/worksheets/sheet1.xml']) && !Object.keys(z3).some((n) => n.startsWith('xl/media/')), Object.keys(z3).join());
  expect.ok(z3['xl/worksheets/sheet1.xml'].includes('CÔNG TY')); expect.equal(K.read(s3, `print(json.dumps(s['B2'].comment.text))`), 'Ghi chú thật');
};
