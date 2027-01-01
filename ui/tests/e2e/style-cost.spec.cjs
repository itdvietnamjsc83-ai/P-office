/* 27/12/2026 – Mở và sửa tệp dài trên điện thoại chậm gần gấp đôi màn trong: luật ".workspace:has(.thumbs) .work-center" bắt trình duyệt tính lại kiểu
   của cả tài liệu mỗi lần thêm một nút chữ. Canh: không luật nào đặt :has() ở phần tử bao ngoài vùng soạn rồi trỏ xuống con của nó; dải ảnh nhỏ
   của Slide trên điện thoại vẫn nằm dưới trang chiếu. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const root = new URL(baseURL).origin;
  await page.setViewportSize({ width: 384, height: 832 });
  await page.addInitScript(() => { window.__poMobile = true; });
  await page.goto(root + '/?ff=phone');
  step('Luật hiển thị: phần tử bao ngoài không dùng :has() để trỏ xuống con');
  const bad = await page.evaluate(() => {
    const out = [], outer = /(^|[\s>+~])(html|body|[^\s>+~]*\.(app|frame|doc-host|workspace|work-center|writer-scroll|doc-zoom|doc|ff-phone|ff-tablet)(?![\w-]))[^\s>+~]*:has\([^)]*\)[^\s>+~]*\s*[\s>+~]\s*\S/;
    const walk = (rs) => { for (const r of rs) { if (r.selectorText && r.selectorText.includes(':has(')) for (const s of r.selectorText.split(/,(?![^(]*\))/)) if (outer.test(s.trim())) out.push(s.trim()); if (r.cssRules) walk(r.cssRules); } };
    for (const sh of document.styleSheets) walk(sh.cssRules);
    return out;
  });
  expect.deepEqual(bad, []);
  step('Slide trên điện thoại: dải ảnh nhỏ nằm ngang dưới trang chiếu');
  await page.locator('.launch').filter({ hasText: /Slide/ }).first().click(); await page.waitForSelector('.doc-host:not([hidden]) .thumbs');
  const [t, c] = await page.evaluate(() => ['.thumbs', '.work-center'].map((s) => { const r = document.querySelector('.doc-host:not([hidden]) ' + s).getBoundingClientRect(); return { top: r.top, bottom: r.bottom, w: r.width }; }));
  expect.ok(t.top >= c.bottom - 1, 'dải ảnh nhỏ dưới trang chiếu'); expect.ok(t.w > 370, 'dải rộng hết màn');
};
