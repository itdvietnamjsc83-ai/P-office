/* Enter / Ctrl+Enter ở cuối tài liệu có bảng ký tên sát mép trang (góp ý 17/12/2026: "không thấy trang mới đâu", "trang bị nhảy lung tung"):
   chia trang không được đẩy đoạn hai lần (khoảng trắng lớn đầu trang), bảng không vắt qua mép trang, Ctrl+Enter thêm trang mới ngay,
   màn hình không nhảy khi gõ. Nguyên nhân cũ: trình duyệt tự cuộn bù khi chia trang, phần chia trang đo theo mốc cũ. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'sig-page.docx');
  execFileSync('python3', [join(__dirname, '..', 'fixtures', 'make_sig_page.py'), f, '30']);
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f);
  await page.waitForFunction(() => /Đoạn 1:/.test(document.querySelector('.body-ed')?.textContent ?? ''));
  await page.waitForTimeout(600);
  /** khối nằm ngoài trang, đoạn bị đẩy lệch đầu trang, số trang */
  const check = () => page.evaluate(() => {
    const sheets = [...document.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect());
    const z = sheets[0].height / parseFloat(document.querySelector('.body-sec .sheet').style.height);
    const blocks = [...document.querySelectorAll('.body-ed > *')].filter((b) => !b.classList.contains('brk'));
    const outside = blocks.filter((b) => { const r = b.getBoundingClientRect(); return !sheets.some((s) => r.top >= s.top - 1 && r.bottom <= s.bottom + 1); }).map((b) => b.tagName + ':' + (b.textContent || '').slice(0, 12));
    const flowPad = parseFloat(getComputedStyle(document.querySelector('.body-flow')).paddingTop);
    const badPush = [...document.querySelectorAll('.body-ed > [data-push]')].map((b) => { const r = b.getBoundingClientRect(); const s = sheets.find((x) => r.top >= x.top && r.top < x.bottom); return s ? (r.top - s.top) / z - flowPad : 9999; }).filter((d) => Math.abs(d) > 3);
    return { pages: sheets.length, outside, badPush };
  });
  const caretY = () => page.evaluate(() => { const r = getSelection().getRangeAt(0); const rc = r.getClientRects()[0] ?? r.startContainer.parentElement?.getBoundingClientRect() ?? r.startContainer.getBoundingClientRect(); return rc.top; });

  step('Mở tệp: bảng ký tên nằm trọn trang 2');
  let c = await check();
  expect.deepEqual([c.outside, c.badPush], [[], []]);
  const p0 = c.pages;

  step('Con trỏ ở đoạn trống cuối, Enter 8 lần → không đoạn nào bị đẩy hai lần, bảng không vắt mép trang, màn hình không nhảy');
  await page.evaluate(() => { const ps = document.querySelectorAll('.body-ed > p'); const p = ps[ps.length - 1]; p.scrollIntoView({ block: 'center' }); const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await page.waitForTimeout(200);
  let y = await caretY(); let maxJump = 0;
  for (let i = 0; i < 8; i++) {
    await page.keyboard.press('Enter'); await page.waitForTimeout(260);
    const y2 = await caretY(); maxJump = Math.max(maxJump, Math.abs(y2 - y)); y = y2;
  }
  c = await check();
  expect.deepEqual([c.outside, c.badPush], [[], []], 'sau Enter');
  expect.ok(maxJump < 60, `con trỏ trên màn hình dời tối đa ${Math.round(maxJump)}px mỗi lần Enter`);

  step('Ctrl+Enter → thêm trang mới ngay, con trỏ ở đầu trang mới; gõ chữ vào trang mới');
  await page.keyboard.press('ControlOrMeta+Enter'); await page.waitForTimeout(500);
  c = await check();
  expect.equal(c.pages, p0 + 1, 'có thêm một trang');
  expect.deepEqual([c.outside, c.badPush], [[], []], 'sau Ctrl+Enter');
  await page.keyboard.type('Trang mới'); await page.waitForTimeout(400);
  const onLast = await page.evaluate(() => { const sheets = [...document.querySelectorAll('.body-sec .sheet')]; const s = sheets[sheets.length - 1].getBoundingClientRect(); const p = [...document.querySelectorAll('.body-ed > p')].find((x) => x.textContent === 'Trang mới'); const r = p.getBoundingClientRect(); return r.top >= s.top && r.bottom <= s.bottom; });
  expect.ok(onLast, '"Trang mới" nằm trên trang cuối');
};
