/* Góp ý 18/12/2026 11:49: sổ dự toán có trang "Định mức" ít công thức mà mở mất 10 giây, vào được thì treo rồi báo
   "Out of Memory". Nguyên nhân: độ rộng cột đặt tới cột 16.147 → lưới vẽ 16.000 ô mỗi hàng; 37.000 tên vùng hỏng làm
   khóa bộ đệm công thức dài ~1 MB và hộp Tên dựng 37.000 <option> mỗi lần vẽ.
   Kịch bản: sổ nặng sinh bằng make_heavy_xlsx.py (6.000 dòng dữ liệu, ~26.000 công thức IF/AND lồng, SUMIFS/COUNTIFS/
   INDEX-MATCH/VLOOKUP/SUMPRODUCT/MAXIFS theo cả cột, 30.000 tên vùng hỏng, ẩn cột W:XFD) – đo thời gian mở, chuyển trang,
   sửa ô kéo theo tính lại, cuộn ngang; so giá trị với Python. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'heavy.xlsx');
  execFileSync('python3', ['-I', join(__dirname, '..', 'fixtures', 'make_heavy_xlsx.py'), f]);
  const E = JSON.parse(fs.readFileSync(f.replace('.xlsx', '.expect.json'), 'utf8'));
  page.setDefaultTimeout(60000);
  const nb = page.locator('.namebox:visible').first();
  const go = async (a) => { await nb.fill(a); await nb.press('Enter'); await page.waitForTimeout(30); };
  const tab = (name) => page.locator('.sheet-tabs:visible button').filter({ hasText: new RegExp('^\\s*' + name + '\\s*$') }).first();
  const idle = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => setTimeout(r, 0))));
  const timed = async (fn) => { const t = Date.now(); await fn(); await idle(); return Date.now() - t; };
  const num = async (a) => {
    if (!(await page.locator(`.cells:visible td[data-a="${a}"]`).count())) await go(a);
    let t = (await page.locator(`.cells:visible td[data-a="${a}"]`).first().innerText()).trim();
    if (/E[+-]|^#/.test(t)) { // số không vừa cột: nới cột rồi đọc
      await page.locator(`.cells:visible thead th`).filter({ hasText: new RegExp(`^${a.replace(/\d+/, '')}$`) }).first().locator('.col-rsz').first().dblclick(); await page.waitForTimeout(200);
      t = (await page.locator(`.cells:visible td[data-a="${a}"]`).first().innerText()).trim();
    }
    return /^-?[\d.]+(,\d+)?$/.test(t) ? +t.replace(/\./g, '').replace(',', '.') : t;
  };
  const tdCount = () => page.evaluate(() => document.querySelectorAll('.doc-host:not([hidden]) .sheet-scroll:not(.pane) .cells td').length);
  const typeAt = async (a, v) => { await go(a); await page.keyboard.type(String(v)); await page.keyboard.press('Enter'); };

  step('Mở sổ 26.000 công thức + 30.000 tên vùng hỏng: hiện đủ trang tính');
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  const tOpen = await timed(async () => { await ch.setFiles(f); await tab('Định mức').waitFor(); await page.waitForSelector('.cells:visible td[data-a="A1"]'); });
  step(`  mở: ${tOpen} ms`);
  expect.ok(tOpen < 12000, 'mở sổ quá chậm: ' + tOpen + ' ms');

  step('Sang trang "Định mức" (độ rộng cột đặt tới cột 16.147): không treo, chỉ vẽ các cột trong tầm nhìn');
  const tSw = await timed(async () => { await tab('Định mức').click(); await page.waitForSelector('.cells:visible td[data-a="F5"]'); });
  step(`  chuyển trang: ${tSw} ms, ô đang vẽ: ${await tdCount()}`);
  expect.ok(tSw < 3000, 'chuyển sang trang Định mức chậm: ' + tSw + ' ms');
  expect.ok((await tdCount()) < 6000, 'lưới vẽ quá nhiều ô: ' + (await tdCount()));
  for (const [a, v] of Object.entries(E.dm)) expect.ok(Math.abs((await num(a)) - v) < 0.01, `${a} = ${await num(a)} ≠ ${v}`);

  step('Sửa ngưỡng N3 → 300 công thức IF/AND lồng tính lại ngay, đúng giá trị');
  const tEd = await timed(async () => { await typeAt('N3', 5); });
  step(`  sửa + tính lại: ${tEd} ms`);
  expect.ok(tEd < 3000, 'tính lại sau khi sửa chậm: ' + tEd + ' ms');
  const thr = [5, ...E.thr.slice(1)];
  const pick = (x, vals) => { for (let k = 0; k < thr.length; k++) if (x <= thr[k]) return vals[k]; return vals[5]; };
  for (const r of ['5', '6', '7', '8']) {
    const row = E.dm_rows[r];
    await go('A' + r);
    expect.equal(await num('F' + r), pick(row.d, row.vals), 'F' + r + ' sau khi đổi ngưỡng');
    expect.equal(await num('H' + r), pick(row.d, [...thr, thr[4] * 2]), 'H' + r + ' sau khi đổi ngưỡng');
  }
  await go('A1');

  step('Cuộn ngang tới cuối vùng có độ rộng (cột 16.147): vẫn thao tác được, lưới không phình');
  const tScroll = await timed(async () => { await go('WVQ5'); });
  step(`  đi tới WVQ5: ${tScroll} ms, ô đang vẽ: ${await tdCount()}`);
  expect.ok(tScroll < 5000, 'đi tới cột xa chậm: ' + tScroll + ' ms');
  await go('A1'); await idle();
  expect.ok((await tdCount()) < 6000, 'quay về A1 lưới vẫn giữ quá nhiều ô: ' + (await tdCount()));

  step('Trang "Tổng hợp": SUMIFS/COUNTIFS/INDEX-MATCH/VLOOKUP/SUMPRODUCT/MAXIFS theo cả cột 6.000 dòng đúng như Python');
  const tSw2 = await timed(async () => { await tab('Tổng hợp').click(); await page.waitForSelector('.cells:visible td[data-a="B2"]'); });
  step(`  chuyển trang: ${tSw2} ms`);
  expect.ok(tSw2 < 3000, 'chuyển sang Tổng hợp chậm: ' + tSw2 + ' ms');
  for (const [k, g] of [[2, 'N1'], [3, 'N2'], [41, 'N40']]) {
    const x = E.th[g];
    expect.equal(await num('B' + k), x.sum, 'B' + k); expect.equal(await num('C' + k), x.cnt, 'C' + k);
    expect.equal(await num('D' + k), x.first, 'D' + k); expect.equal(await num('E' + k), x.price, 'E' + k);
    expect.equal(await num('F' + k), x.prod, 'F' + k); expect.equal(await num('G' + k), x.mx, 'G' + k);
  }
  await go('A1');

  step('Sửa đơn giá một dòng ở "Dữ liệu" → tổng nhóm ở "Tổng hợp" cập nhật');
  await tab('Dữ liệu').click(); await page.waitForSelector('.cells:visible td[data-a="D2"]');
  const [g0, q0, p0] = E.rows0[0];
  const tEd2 = await timed(async () => { await typeAt('D2', p0 + 1000); });
  step(`  sửa + tính lại: ${tEd2} ms`);
  expect.ok(tEd2 < 3000, 'sửa dữ liệu nguồn chậm: ' + tEd2 + ' ms');
  await tab('Tổng hợp').click(); await page.waitForSelector('.cells:visible td[data-a="B2"]');
  expect.equal(await num('B2'), E.th[g0].sum + q0 * 1000, 'B2 sau khi sửa đơn giá');

  step('Trang ẩn mọi cột W:XFD: không vẽ 16.000 cột ẩn');
  await tab('Ẩn cột').click(); await page.waitForSelector('.cells:visible td[data-a="V30"]'); await idle();
  // hàng mặc định của tệp Excel 20 px (15 pt) nên khung nhìn chứa nhiều hàng hơn trước (24 px): ~3.500 ô; lỗi vẽ cả 16.000 cột ẩn thì hàng chục nghìn
  expect.ok((await tdCount()) < 4500, 'trang ẩn cột vẽ quá nhiều ô: ' + (await tdCount()));
  expect.equal(await num('V30'), 30 * 22);

  step('Hộp Tên chỉ liệt kê tên dùng được (bỏ 30.000 tên #REF!/sổ ngoài)');
  const opts = await page.evaluate(() => [...document.querySelectorAll('#poffice-names option')].map((o) => o.value));
  expect.ok(opts.length <= 3001, 'hộp Tên liệt kê ' + opts.length + ' tên');
  expect.ok(opts.includes('NguongDau'), 'thiếu tên NguongDau');
};
