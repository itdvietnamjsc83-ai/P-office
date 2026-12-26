/* Đợt 5 – hiệu năng theo Mục 9 của kế hoạch: mở tài liệu vừa phải ≤ 2 s; bảng 100.000 ô, văn bản 100 trang,
   bài 100 trang chiếu mở được và thao tác được; chuyển tab Ribbon ≤ 100 ms; gõ phím không trễ trên tài liệu 100 trang;
   lưu không khóa giao diện. Số đo ghi vào tests/out/e2e/perf-report.{json,md}. Ngưỡng ở đây nới cho máy chạy kiểm thử
   (không GPU, 4 nhân); ngưỡng chính thức (Mục 9) ghi cạnh từng số. */
const { join } = require('node:path');
const { existsSync, writeFileSync, statSync } = require('node:fs');
const { execFileSync } = require('node:child_process');
const median = (a) => { const s = [...a].sort((x, y) => x - y); return s.length ? s[Math.floor(s.length / 2)] : 0; };
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  const perf = join(fixtures, 'perf');
  if (!existsSync(join(perf, 'perf_cong_thuc.xlsx')) || !existsSync(join(perf, 'perf_100k_o.xlsx')) || !existsSync(join(perf, 'perf_100_trang.docx')) || !existsSync(join(perf, 'perf_100_slide.pptx'))) {
    step('sinh tệp đo hiệu năng'); execFileSync('python3', ['-I', join(perf, 'make_perf.py')], { stdio: 'ignore' });
  }
  const R = { openSample: {}, openBig: {}, ribbon: {}, typing: {}, sheet: {}, slide: {}, save: {} };
  const open = async (file, ready) => {
    await page.goto(baseURL); await page.reload();
    const t0 = Date.now();
    const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
    await ch.setFiles(file);
    await page.waitForSelector(ready, { timeout: 90000 });
    return Date.now() - t0;
  };
  /** thời gian (ms) từ khi bấm tab đến khi vẽ xong (2 khung hình) – đo trong trang */
  const ribbonSwitch = async () => page.evaluate(async () => {
    const tabs = Array.from(document.querySelectorAll('nav.tabs button.tab:not(.file)'));
    const raf2 = () => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const times = [];
    for (const t of tabs) { const t0 = performance.now(); t.click(); await raf2(); times.push(performance.now() - t0); }
    tabs[0]?.click(); await raf2();
    return times;
  });

  step('mở tài liệu vừa phải (mục tiêu ≤ 2 s)');
  R.openSample.docx = await open(join(fixtures, 'sample1.docx'), '.body-ed h1.title');
  R.openSample.xlsx = await open(join(fixtures, 'sample1.xlsx'), 'td[data-a="A1"]');
  R.openSample.pptx = await open(join(fixtures, 'sample1.pptx'), '.thumb');

  step('Writer: văn bản 100 trang – mở, chia trang, chuyển tab, gõ phím');
  R.openBig.docx = await open(join(perf, 'perf_100_trang.docx'), '.body-ed h1');
  const t1 = Date.now();
  for (let i = 0; i < 600; i++) { // chờ chia trang xong (thanh trạng thái ghi tổng ≥ 90 trang)
    const n = await page.$eval('.statusbar', (e) => Number(/tổng (\d+)/.exec(e.textContent)?.[1] ?? 0)).catch(() => 0);
    if (n >= 90) { R.openBig.docxPages = n; break; }
    await page.waitForTimeout(100);
  }
  R.openBig.docxPaginate = Date.now() - t1;
  R.ribbon.writer = median(await ribbonSwitch());
  // gõ ở cuối tài liệu: đo từ lúc chèn ký tự đến khi vẽ xong 2 khung hình (gồm chia trang lại)
  await page.evaluate(() => { const ps = document.querySelectorAll('.body-ed p'); const p = ps[ps.length - 1]; p.scrollIntoView(); const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); (p.closest('[contenteditable]') || p).focus(); });
  const typing = [];
  for (let i = 0; i < 12; i++) {
    const t0 = Date.now();
    await page.keyboard.type('a');
    await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
    typing.push(Date.now() - t0);
  }
  R.typing.writer100 = median(typing.slice(2)); R.typing.writer100Max = Math.max(...typing.slice(2));

  step('Sheet: 100.000 ô – mở, cuộn tới cuối, sửa ô có công thức phụ thuộc, lưu');
  R.openBig.xlsx = await open(join(perf, 'perf_100k_o.xlsx'), 'td[data-a="A1"]');
  R.ribbon.sheet = median(await ribbonSwitch());
  const t2 = Date.now();
  await page.evaluate(() => { const sc = document.querySelector('.sheet-scroll'); sc.scrollTop = 24 * 1000; }); // lưới ảo: nhảy thẳng tới hàng 1000 (cao hàng 24 px)
  await page.waitForSelector('td[data-a="A1001"]', { timeout: 20000 });
  R.sheet.scrollToEnd = Date.now() - t2;
  await page.evaluate(() => { const sc = document.querySelector('.sheet-scroll'); sc.scrollTop = 0; });
  await page.waitForSelector('td[data-a="B2"]', { timeout: 20000 });
  // lưới chỉ vẽ các cột trong tầm nhìn → cuộn ngang tới cột CM để đọc giá trị công thức, rồi cuộn về B2 để sửa
  const colW = await page.$eval('td[data-a="B2"]', (e) => e.getBoundingClientRect().width);
  const toCol = async (right) => {
    if (!right) { await page.evaluate(() => { document.querySelector('.sheet-scroll').scrollLeft = 0; }); return; }
    // lưới mở rộng dần theo cuộn: cuộn tới khi cột CM được vẽ
    for (let i = 0; i < 40 && !(await page.$('td[data-a="CM2"]')); i++) { await page.evaluate((w) => { const sc = document.querySelector('.sheet-scroll'); sc.scrollLeft = Math.min(w * 84, sc.scrollWidth); }, colW); await page.waitForTimeout(16); }
  };
  await toCol(true);
  await page.waitForSelector('td[data-a="CM2"]', { timeout: 20000 });
  const before = await page.$eval('td[data-a="CM2"]', (e) => e.textContent);
  await toCol(false); await page.waitForSelector('td[data-a="B2"]', { timeout: 20000 });
  const t3 = Date.now();
  await page.click('td[data-a="B2"]'); await page.keyboard.type('100000'); await page.keyboard.press('Enter');
  await toCol(true);
  let after = before;
  for (let i = 0; i < 200; i++) { after = await page.$eval('td[data-a="CM2"]', (e) => e.textContent).catch(() => ''); if (after && after !== before) break; await page.waitForTimeout(25); }
  R.sheet.editRecalc = Date.now() - t3;
  expect.notEqual(after, before, 'CM2 (=SUM hàng 2) phải đổi sau khi sửa B2');
  const t4 = Date.now();
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 60000 }), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'perf-100k-e2e.xlsx'); await dl.saveAs(saved);
  R.save.xlsx100k = Date.now() - t4; R.save.xlsxBytes = statSync(saved).size;
  // giao diện vẫn phản hồi ngay sau khi lưu
  R.ribbon.sheetAfterSave = median(await ribbonSwitch());

  step('Sheet: sổ ~125.000 công thức liên kết chéo 3 trang (VLOOKUP, SUMIF, SUMPRODUCT, cộng dồn 20.000 hàng) – mở, chuyển trang, sửa ô, đi tới cuối');
  const vis = (a) => `td[data-a="${a}"]`;
  const visText = (a) => page.evaluate((a) => [...document.querySelectorAll(`td[data-a="${a}"]`)].filter((e) => e.offsetParent).pop()?.textContent ?? '', a);
  const raf2 = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  const sheetTab = async (n) => { const t0 = Date.now(); await page.evaluate((n) => [...document.querySelectorAll('.sheet-tabs button')].filter((e) => e.offsetParent && e.textContent.trim() === n).pop().click(), n); await raf2(); return Date.now() - t0; };
  const tOpen = Date.now();
  await open(join(perf, 'perf_cong_thuc.xlsx'), vis('A2'));
  await page.waitForFunction(() => [...document.querySelectorAll('td[data-a="A2"]')].some((e) => e.offsetParent && e.textContent.includes('SP00002')), null, { timeout: 90000 });
  R.openBig.xlsxFormulas = Date.now() - tOpen;
  R.sheet.tabFormulas = await sheetTab('Tính');
  expect.ok(/^\d+$/.test((await visText('C30')).replace(/\./g, '')), 'cột cộng dồn tính được');
  const d2 = await visText('D2');
  expect.ok(d2 && !d2.startsWith('#'), 'VLOOKUP tính được (' + d2 + ')');
  const t6 = Date.now();
  await page.locator('td[data-a="H5"]:visible').last().click(); await page.keyboard.type('12'); await page.keyboard.press('Enter'); await raf2();
  R.sheet.editFormulas = Date.now() - t6;
  const t7 = Date.now(); await page.keyboard.press('ControlOrMeta+End'); await raf2(); R.sheet.ctrlEndFormulas = Date.now() - t7;
  R.sheet.tabSummary = await sheetTab('Tổng hợp');
  const sp = await visText('D2');
  expect.ok(sp && !sp.startsWith('#'), 'SUMPRODUCT có điều kiện tính được (' + sp + ')');
  expect.ok(await page.locator('td[data-a="A1"]:visible').count() > 0, 'trang Tổng hợp hiện từ A1 (không giữ vị trí cuộn của trang Tính)');

  step('Slide: 100 trang chiếu – mở, chuyển tới trang 100, chuyển tab');
  R.openBig.pptx = await open(join(perf, 'perf_100_slide.pptx'), '.thumb');
  R.ribbon.slide = median(await ribbonSwitch());
  const t5 = Date.now();
  await page.evaluate(() => { const th = document.querySelectorAll('.thumb'); th[th.length - 1].scrollIntoView(); th[th.length - 1].click(); });
  await page.waitForFunction(() => /Trang 100/.test(document.querySelector('.slide-stage')?.textContent || ''), null, { timeout: 20000 })
    .catch(async (e) => { throw new Error(`${e.message} – ${JSON.stringify(await page.evaluate(() => ({ thumbs: document.querySelectorAll('.thumb').length, on: [...document.querySelectorAll('.thumb')].findIndex((t) => /\b(on|sel|active|cur)\b/.test(t.className)), stage: (document.querySelector('.slide-stage')?.textContent || '').slice(0, 120) })))}`); });
  R.slide.goLast = Date.now() - t5;
  R.slide.count = await page.$$eval('.thumb', (t) => t.length);

  const rows = [
    ['Mở sample1.docx', R.openSample.docx, '≤ 2000', 3000], ['Mở sample1.xlsx', R.openSample.xlsx, '≤ 2000', 3000], ['Mở sample1.pptx', R.openSample.pptx, '≤ 2000', 3000],
    ['Mở văn bản 100 trang (hiện trang đầu)', R.openBig.docx, 'mở được', 15000], ['Chia trang xong văn bản 100 trang', R.openBig.docxPaginate, 'không khóa giao diện', 60000],
    ['Mở bảng 100.000 ô', R.openBig.xlsx, 'mở được', 15000], ['Cuộn tới hàng 1000 (100.000 ô)', R.sheet.scrollToEnd, 'tức thì', 3000], ['Sửa ô có 10 công thức phụ thuộc (100.000 ô)', R.sheet.editRecalc, 'không trễ', 3000],
    ['Lưu bảng 100.000 ô', R.save.xlsx100k, 'không khóa giao diện', 20000],
    ['Mở sổ 125.000 công thức liên kết chéo', R.openBig.xlsxFormulas, 'mở được, không treo', 20000], ['Chuyển sang trang 120.000 công thức', R.sheet.tabFormulas, 'tức thì', 3000],
    ['Sửa một ô trong sổ 125.000 công thức', R.sheet.editFormulas, 'không trễ', 2000], ['Ctrl+End (chuỗi cộng dồn 20.000 hàng)', R.sheet.ctrlEndFormulas, 'không treo', 8000], ['Chuyển sang trang Tổng hợp (SUMPRODUCT 20.000 hàng × 50)', R.sheet.tabSummary, 'không treo', 8000], ['Mở bài 100 trang chiếu', R.openBig.pptx, 'mở được', 15000], ['Chuyển tới trang chiếu 100', R.slide.goLast, 'tức thì', 2000],
    ['Chuyển tab Ribbon – Writer (trung vị)', R.ribbon.writer, '≤ 100', 100], ['Chuyển tab Ribbon – Sheet (trung vị)', R.ribbon.sheet, '≤ 100', 100], ['Chuyển tab Ribbon – Slide (trung vị)', R.ribbon.slide, '≤ 100', 100], ['Chuyển tab Ribbon – Sheet sau khi lưu', R.ribbon.sheetAfterSave, '≤ 100', 100],
    ['Gõ phím cuối văn bản 100 trang (trung vị, gồm chia trang lại)', R.typing.writer100, 'không trễ nhận thấy (≤ 100)', 150], ['Gõ phím cuối văn bản 100 trang (tối đa)', R.typing.writer100Max, '', 400],
  ];
  const md = ['# Hiệu năng (Đợt 5) – máy kiểm thử 4 nhân, không GPU, Chromium headless', '', '| Phép đo | ms | Mục tiêu Mục 9 | Ngưỡng kiểm thử |', '|---|---:|---|---:|', ...rows.map((r) => `| ${r[0]} | ${Math.round(r[1])} | ${r[2]} | ${r[3]} |`), '', `Văn bản 100 trang chia được ${R.openBig.docxPages} trang; bài trình chiếu ${R.slide.count} trang; tệp lưu ${R.save.xlsxBytes} byte.`].join('\n');
  writeFileSync(join(out, 'perf-report.json'), JSON.stringify(R, null, 1)); writeFileSync(join(out, 'perf-report.md'), md);
  step(md.split('\n').slice(4, 4 + rows.length).join(' · ').replace(/\|/g, '').replace(/\s+/g, ' ').slice(0, 600));
  const over = rows.filter((r) => !(r[1] <= r[3])).map((r) => `${r[0]}: ${Math.round(r[1])} ms > ${r[3]}`);
  expect.deepEqual(over, []);
  expect.ok(R.openBig.docxPages >= 90, 'văn bản 100 trang chỉ chia được ' + R.openBig.docxPages);
  expect.equal(R.slide.count, 100);
};
