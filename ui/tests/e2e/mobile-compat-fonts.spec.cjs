/* Góp ý 20/12/2026 (APK 1.0.13): Android không có Times New Roman/Arial/Calibri… → phông thay thế rộng hơn, tệp Word
   31 trang thành 53 trang, bảng tràn lề. Bản Android nạp bộ phông cùng số đo (public/fonts/compat) dưới đúng tên phông
   Windows. Kiểm (giả lập Android bằng ?compatFonts=1): có nạp, mỗi phông đo cùng bề rộng với phông cùng số đo
   (Liberation/Carlito/Caladea của máy làm việc), tiếng Việt có dấu đủ chữ; máy tính không nạp. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  step('Máy tính: không nạp bộ phông thay thế');
  let ctx = await browser.newContext({ viewport: { width: 1366, height: 900 } });
  let page = await ctx.newPage();
  await page.goto(baseURL);
  await page.waitForSelector('.launch-writer');
  expect.equal(await page.locator('#po-compat-fonts').count(), 0, 'không có thẻ nạp phông');
  await ctx.close();

  step('Android (giả lập): nạp phông, đo chữ tiếng Việt cùng bề rộng với phông cùng số đo');
  ctx = await browser.newContext({ viewport: { width: 884, height: 1030 }, hasTouch: true });
  page = await ctx.newPage();
  await page.goto(baseURL + '?ff=tablet&compatFonts=1');
  await page.waitForSelector('.launch-writer');
  expect.equal(await page.locator('#po-compat-fonts').count(), 1, 'có thẻ nạp phông');
  const r = await page.evaluate(async () => {
    const S = 'Báo cáo đề xuất chủ trương đầu tư – Đài Truyền hình Việt Nam 29.224.100.000 ỰỪỮ ẫậ';
    const out = {};
    // Georgia → Gelasio: máy làm việc không có Gelasio để đối chiếu bề rộng, chỉ kiểm đã nạp và có chữ Việt
    for (const [win, twin] of [['Times New Roman', 'Liberation Serif'], ['Arial', 'Liberation Sans'], ['Courier New', 'Liberation Mono'], ['Calibri', 'Carlito'], ['Cambria', 'Caladea'], ['Georgia', null]]) {
      for (const st of ['', 'bold ', 'italic ']) await document.fonts.load(`${st}20px "${win}"`, S);
      const faces = [...document.fonts].filter((f) => f.family.replace(/"/g, '') === win);
      const c = document.createElement('canvas').getContext('2d');
      // Caladea (Cambria) không có chữ tiếng Việt – đo chữ không dấu
      const T = win === 'Cambria' ? 'Bao cao de xuat chu truong dau tu 29.224.100.000' : S;
      const w = (f) => { c.font = f; return c.measureText(T).width; };
      out[win] = { faces: faces.length, loaded: faces.filter((f) => f.status === 'loaded').length, w: w(`20px "${win}"`), twin: twin ? w(`20px "${twin}"`) : null, wb: w(`bold 20px "${win}"`), twinb: twin ? w(`bold 20px "${twin}"`) : null, vi: document.fonts.check(`20px "${win}"`, 'ự') };
    }
    return out;
  });
  for (const [f, v] of Object.entries(r)) {
    expect.ok(v.faces >= 4 && v.loaded >= 2, `${f}: đã nạp (${v.loaded}/${v.faces} mặt chữ)`);
    if (v.twin !== null) expect.ok(Math.abs(v.w - v.twin) < 0.6 && Math.abs(v.wb - v.twinb) < 0.6, `${f}: bề rộng ${v.w.toFixed(1)} / ${v.twin.toFixed(1)}, đậm ${v.wb.toFixed(1)} / ${v.twinb.toFixed(1)}`);
    else expect.ok(v.vi, `${f}: có chữ tiếng Việt`);
  }
  await ctx.close();
};
