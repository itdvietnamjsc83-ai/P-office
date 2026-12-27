/* 27/12/2026 – Hiệu năng khi chọn cả trang tính nhiều hàng rồi định dạng, sao chép, xóa. Trước đây trang 20.000 hàng × 10 cột trên máy yếu:
   xóa hết 23 giây, sao chép 22 giây, gạch chân 14 giây (sao sâu từng ô bằng structuredClone, bản phục hồi phân tích lại cả phần ô của tệp gốc
   ngay lúc đang thao tác). Kiểm cả kết quả: định dạng đủ ô, hoàn tác đủ, bản chép giữ chữ và kiểu. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
const N = 6000;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'all-format.xlsx');
  execFileSync('python3', ['-I', '-c', `import openpyxl,sys
from openpyxl.styles import Font,PatternFill
w=openpyxl.Workbook(); s=w.active
for r in range(1,${N}+1):
    s.append(['Hàng %d'%r,r,r*2,'=B%d+C%d'%(r,r),'a & <b>',r/4,'x','y','z','=SUM(B%d:C%d)'%(r,r)])
s['A1'].font=Font(bold=True,color='FFFF0000'); s['A1'].fill=PatternFill('solid',fgColor='FFFFFF00')
w.save(sys.argv[1])`, f]);
  await page.addInitScript(() => {
const s = DataTransfer.prototype.setData; DataTransfer.prototype.setData = function (k, v) { (window.__clipD ??= {})[k] = v; return s.call(this, k, v); }; // Safari trả đối tượng clipboardData mới mỗi lần đọc nên gắn ở lớp gốc
  });
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f); await page.waitForSelector('.cells:visible td[data-a="A1"]');
  const td = (a) => page.locator(`.cells:visible td[data-a="${a}"]`).first(), css = (a, k) => td(a).evaluate((e, k) => getComputedStyle(e)[k], k);
  const idle = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => setTimeout(r, 0))));
  const timed = async (name, fn, lim = 6000) => { const t = Date.now(); await fn(); await idle(); const ms = Date.now() - t; console.log(`      ${name} ${ms} ms`); expect.ok(ms < lim, `${name} ${ms} ms`); };
  const key = (k) => () => page.keyboard.press('ControlOrMeta+' + k);
  const last = async () => { await page.keyboard.press('ControlOrMeta+End'); await td('J' + N).waitFor(); };

  step('Chọn tất cả, đổi phông, cỡ, đậm, nghiêng, gạch chân: đủ mọi ô, không đứng lâu');
  await td('B2').click(); await timed('chọn tất cả', key('a'));
  const pick = (label, v) => page.evaluate(([l, v]) => { const e = [...document.querySelectorAll('select, input')].find((x) => x.offsetParent && x.getAttribute('aria-label') === l), P = e.tagName === 'SELECT' ? HTMLSelectElement : HTMLInputElement; Object.getOwnPropertyDescriptor(P.prototype, 'value').set.call(e, v); e.dispatchEvent(new Event(e.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true })); if (e.tagName === 'INPUT') e.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true })); }, [label, v]);
  const font = await page.evaluate(() => { const e = [...document.querySelectorAll('select')].find((x) => x.offsetParent && x.getAttribute('aria-label') === 'Phông'); return e ? [...e.options].map((o) => o.value).find((v) => v !== e.value) : 'Arial'; });
  await timed('đổi phông', () => pick('Phông', font)); await timed('đổi cỡ', () => pick('Cỡ', '14'));
  await timed('đậm', key('b')); await timed('nghiêng', key('i')); await timed('gạch chân', key('u'));
  await last();
  expect.ok((await css('J' + N, 'fontFamily')).includes(font), 'phông ô cuối'); expect.equal(await css('J' + N, 'fontStyle'), 'italic'); expect.ok(+(await css('J' + N, 'fontWeight')) >= 600, 'đậm ô cuối');
  expect.ok(Math.abs(parseFloat(await css('J' + N, 'fontSize')) - 14 * 96 / 72) < 0.6, 'cỡ ô cuối'); expect.equal((await td('J' + N).innerText()).trim(), String(N * 3).replace(/\B(?=(\d{3})+$)/g, (await td('J' + N).innerText()).includes('.') ? '.' : ''));

  step('Hoàn tác từng bước, làm lại');
  await timed('hoàn tác', key('z')); await timed('hoàn tác', key('z')); expect.equal(await css('J' + N, 'fontStyle'), 'normal'); await timed('làm lại', key('y')); expect.equal(await css('J' + N, 'fontStyle'), 'italic');

  step('Sao chép cả trang: HTML giữ màu nền, màu chữ, ký tự đặc biệt; chữ đủ hàng');
  await key('a')(); await timed('sao chép', key('c'), 8000);
  const c = await page.evaluate(() => window.__clipD); const rows = c['text/plain'].split('\r\n');
  expect.equal(rows.length, N); expect.equal(rows[0].split('\t').slice(0, 5).join('|'), 'Hàng 1|1|2|3|a & <b>'); expect.equal((c['text/html'].match(/<tr /g) ?? []).length, N);
  const a1 = await page.evaluate((h) => { const e = new DOMParser().parseFromString(h, 'text/html').querySelector('td'); return [e.style.color, e.style.backgroundColor, e.style.fontStyle, e.textContent]; }, c['text/html'].slice(0, 6000));
  expect.deepEqual(a1, ['rgb(255, 0, 0)', 'rgb(255, 255, 0)', 'italic', 'Hàng 1']);

  step('Còn viền vùng chép: màn hình không phải vẽ lại liên tục');
  await page.keyboard.press('ControlOrMeta+Home'); await page.locator('.ants').first().waitFor({ state: 'attached' });
  expect.ok((await page.locator('.ants').first().evaluate((e) => getComputedStyle(e).animationTimingFunction)).startsWith('steps'), 'viền vùng chép đổi màu theo nhịp');
  await key('a')();

  step('Xóa hết rồi hoàn tác: ô trống, giữ định dạng, công thức trở lại');
  await timed('xóa hết', () => page.keyboard.press('Delete')); await last().catch(() => {}); expect.equal((await td('J' + N).innerText()).trim(), ''); expect.equal(await css('J' + N, 'fontStyle'), 'italic');
  await timed('hoàn tác xóa', key('z')); expect.ok(/^18\.?000$/.test((await td('J' + N).innerText()).trim()), 'công thức ô cuối');
};
