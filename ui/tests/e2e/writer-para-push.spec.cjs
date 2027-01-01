/* Góp ý 10:48 19/12/2026: chọn dòng đầu trang sau → hộp Đoạn văn hiện "Trước 150 pt" (khoảng đệm đẩy sang trang bị đọc nhầm);
   chỉnh giãn dòng/khoảng cách để kéo dòng đó lên trang trên không có tác dụng. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL);
  await page.click('button.launch.launch-writer');
  await page.waitForSelector('.body-ed');
  await page.waitForTimeout(500);
  const H = '.doc-host:not([hidden])';
  step('Danh sách nhiều mục, mỗi mục cách trước 12 pt → một mục bị đẩy sang trang 2');
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = '<ul data-bu="–" style="--bu:&quot;–&quot;">' + Array.from({ length: 40 }, (_, i) => `<li style="margin-top:12pt;margin-bottom:6pt">mục ${i + 1}</li>`).join('') + '</ul><p>hết</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(900);
  const pushed = await page.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed li')].findIndex((l) => l.dataset.push !== undefined));
  expect.ok(pushed > 0, 'có mục bị đẩy sang trang: ' + pushed);
  const flowPages = () => page.evaluate(() => JSON.parse(document.querySelector('.doc-host:not([hidden]) .body-flow').dataset.margins).t.length);
  expect.equal(await flowPages(), 2, '2 trang');

  step('Đặt con trỏ vào mục đầu trang 2 → hộp Đoạn văn hiện Trước = 12 (không phải khoảng đệm)');
  await page.click(`${H} .body-ed li:nth-child(${pushed + 1})`);
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  const L = `${H} .ribbon button.rb-launch[title="Mở hộp thoại Đoạn văn"] >> nth=0`;
  await page.click(L);
  const D = '.dlg[aria-label="Đoạn văn"]';
  await page.waitForSelector(D);
  const before = page.locator(`${D} label.field:has-text("Trước (pt)") input`);
  expect.equal(await before.inputValue(), '12', 'Trước (pt)');
  await page.click(`${D} button:text-is("Hủy")`);

  step('Chọn cả danh sách, đặt Trước = 0 → mọi mục (cả mục đang bị đẩy sang trang) nhận 0 pt');
  await page.evaluate(() => { const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'); const r = document.createRange(); r.setStart(ed.querySelector('li').firstChild, 0); r.setEnd(ed.querySelector('li:last-child').firstChild, 3); getSelection().removeAllRanges(); getSelection().addRange(r); });
  await page.click(L);
  await page.waitForSelector(D);
  await before.fill('0');
  await page.click(`${D} button:text-is("OK")`);
  await page.waitForTimeout(900);
  const st = await page.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed li')].map((l) => l.dataset.push !== undefined ? l.dataset.omt : l.style.marginTop));
  expect.ok(st.every((m) => m === '0pt'), 'mọi mục Trước 0 pt, không còn khoảng đệm: ' + st.join(','));
};
