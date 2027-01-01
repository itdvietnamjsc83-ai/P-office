/* W161, W162 (29/12/2026) – tệp hợp đồng .doc/.docx: đoạn có nền vắt trang chỉ tô phần chữ ở mỗi trang (không phủ chân trang, khe giữa hai trang, đầu trang sau); vạch phân dòng
   vẫn hiện trên đoạn có nền; giãn dòng chính xác không phồng khi chữ khác cỡ đoạn; .doc giữ viền trang, số trang từ 0, hình, hộp chữ, ảnh đầu trang như .docx. */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
const FX = (e) => join(__dirname, '../fixtures/legacy/contract.' + e);
module.exports = async ({ page, browser, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ';
  await page.setViewportSize({ width: 1500, height: 1000 });
  /** màu các điểm ảnh dọc theo một đường trong khung nhìn */
  const col = async (x, y, h) => { const b64 = (await page.screenshot({ clip: { x, y, width: 1, height: h } })).toString('base64'); return page.evaluate(async (b) => { const im = await createImageBitmap(await (await fetch('data:image/png;base64,' + b)).blob()); const c = Object.assign(document.createElement('canvas'), { width: im.width, height: im.height }).getContext('2d'); c.drawImage(im, 0, 0); const d = c.getImageData(0, 0, im.width, im.height).data; return Array.from({ length: im.height }, (_, i) => [d[4 * i], d[4 * i + 1], d[4 * i + 2]].join()); }, b64); };
  /** khe sau trang k: cắt dọc qua vùng chữ, sát mép phải (chữ căn đều nên chọn giữa khoảng trống dưới chữ) */
  const seam = async (k) => {
    await page.evaluate(([H, k]) => { const s = document.querySelectorAll(H + '.body-sec .sheet')[k], sc = document.querySelector(H + '.writer-scroll'); sc.scrollTop += s.getBoundingClientRect().bottom - sc.getBoundingClientRect().top - sc.clientHeight / 2; }, [H, k]); await W.settle(page, 250);
    const g = await page.evaluate(([H, k]) => { const l = document.querySelectorAll(H + '.body-sec .sheet'), a = l[k].getBoundingClientRect(), b = l[k + 1].getBoundingClientRect(), e = document.querySelector(H + '.body-ed').getBoundingClientRect(); return { a: a.bottom, b: b.top, x: e.left + 200, m: a.left + 20 }; }, [H, k]);
    const v = await col(Math.round(g.x), Math.round(g.a) - 150, Math.round(g.b - g.a) + 300), n = v.length, ref = await col(Math.round(g.m), Math.round(g.a) - 150, Math.round(g.b - g.a) + 300);
    return { gap: v.slice(152, n - 152), ref: ref.slice(152, n - 152), foot: v.slice(118, 148), head: v.slice(n - 148, n - 118), all: v };
  };
  const para = (t) => page.locator(H + '.body-ed p').filter({ hasText: new RegExp('^Khoản ' + t + '\\.') });
  const okSeam = async (k, what) => { const s = await seam(k); expect.deepEqual(s.gap, s.ref, what + ': khe giữa hai trang giống hệt chỗ ngoài lề'); expect.deepEqual([...new Set([...s.foot, ...s.head])], ['255,255,255'], what + ': chân trang và đầu trang không bị tô'); return s; };

  for (const e of ['docx', 'doc']) {
    step(`.${e}: mở đủ 4 trang, trang đầu mang số 0, đoạn nền trắng vắt trang không che khe giữa hai trang`);
    await W.openDocx(page, baseURL, FX(e), /Khoản 16/); await W.settle(page, 500);
    expect.equal(await page.locator(H + '.body-sec .sheet').count(), 4, 'số trang');
    expect.equal((await page.locator(H + '.hf-foot, ' + H + '.pf').first().innerText().catch(() => '0')).trim() || '0', '0');
    await okSeam(1, 'nền trắng'); await okSeam(2, 'nền trắng');
    step(`.${e}: mỗi dòng cao đúng 18 pt dù chữ cỡ 14 trong đoạn cỡ 13; vạch phân dòng hiện trên đoạn có nền`);
    for (const t of [1, 2, 3, 4]) { const h = await para(t).evaluate((p) => { const r = document.createRange(); r.selectNodeContents(p); const n = new Set(Array.from(r.getClientRects()).filter((q) => q.width > 3).map((q) => Math.round(q.bottom / 4))).size; return p.getBoundingClientRect().height / n; }); expect.ok(Math.abs(h - 24) < 0.6, `Khoản ${t}: ${h}`); }
    await para(3).scrollIntoViewIfNeeded(); await W.settle(page, 250);
    const q = await para(3).evaluate((p) => { const r = p.getBoundingClientRect(); return { x: r.left + 4, y: r.top }; });
    const runs = await Promise.all([0]).then(async () => { const v = []; for (let i = 0; i < 4; i++) v.push(await col(Math.round(q.x) + i, Math.round(q.y) - 3, 6)); return v; });
    expect.ok(runs.some((v) => v.some((c) => +c.split(',')[0] < 90)), 'có nét chấm ở ranh giới đoạn 2 và 3');
    if (e === 'doc') {
      step('.doc: đường kẻ, chữ nhật, hộp chữ, nhóm hình, ảnh đầu trang, viền trang đều hiện');
      const n = await page.evaluate((H) => ({ sh: document.querySelectorAll(H + '.body-ed .shape').length, tx: /Chữ trong hộp/.test(document.querySelector(H + '.body-ed').textContent), img: document.querySelectorAll(H + '.sheet-ov img, ' + H + '.sheet-ov image').length }), H);
      expect.ok(n.sh >= 4 && n.tx && n.img >= 4, JSON.stringify(n));
    }
  }

  step('Nền màu và viền hai bên: tô từng phần ở hai trang, cạnh viền không chạy qua khe; vẫn đúng sau khi gõ');
  const paint = () => para(7).evaluate((p) => { p.style.backgroundColor = '#FFE699'; p.style.borderLeft = p.style.borderRight = '3px solid #c00000'; p.dispatchEvent(new Event('input', { bubbles: true })); });
  await paint(); await W.settle(page, 500);
  const side = async () => { const g = await page.evaluate((H) => { const p = [...document.querySelectorAll(H + '.body-ed p')].find((x) => /^Khoản 7\./.test(x.textContent)).getBoundingClientRect(); return p.left + 1; }, H); return g; };
  const checkCol = async (what) => { const s = await okSeam(1, what); expect.ok(s.all.slice(0, 60).includes('255,230,153') && s.all.slice(-60).includes('255,230,153'), what + ': hai phần đoạn vẫn có nền'); const x = Math.round(await side()); const v = await col(x, 500 + 0, 1).catch(() => []); void v;
    const g = await page.evaluate((H) => { const l = document.querySelectorAll(H + '.body-sec .sheet'); return { a: l[1].getBoundingClientRect().bottom, b: l[2].getBoundingClientRect().top }; }, H); const w = await col(x, Math.round(g.a) - 150, Math.round(g.b - g.a) + 300); expect.ok(w.slice(0, 50).includes('192,0,0') && w.slice(-50).includes('192,0,0'), what + ': viền ở hai phần'); expect.ok(!w.slice(110, w.length - 110).includes('192,0,0'), what + ': viền không chạy qua khe'); };
  await checkCol('nền màu'); await page.screenshot({ path: join(out, 'gap-shade.png') });
  await para(3).click(); await page.keyboard.press('End'); await page.keyboard.type(' thêm chữ'); await W.settle(page, 600); await checkCol('sau khi gõ');

  step('Lưu và mở lại: nền giữ nguyên, không có dấu vết chia trang trong tệp; chế độ Web không cắt nền');
  const f = await W.saveDocx(page, join(out, 'gap-shade.docx'));
  const xml = execFileSync('python3', ['-I', '-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', f], { maxBuffer: 1e8 }).toString();
  expect.equal((xml.match(/w:fill="FFE699"/g) ?? []).length, 2); expect.ok(/<v:rect[^>]*fillcolor="#FFFF99"/i.test(xml) && /<v:group/.test(xml) && /<w:pgBorders/.test(xml) && /w:start="0"/.test(xml), 'hình, viền trang, số trang đầu còn trong tệp');
  await page.click('button.st-view[title="Bố cục web"]:visible'); await W.settle(page, 400);
  expect.equal(await page.locator(H + '[data-cut], ' + H + '.pg-und').count(), 0);
  await page.click('button.st-view[title="Bố cục in"]:visible').catch(() => {});
  await W.openDocx(page, baseURL, f, /Khoản 16/); await W.settle(page, 500); expect.equal(await page.locator(H + '.body-sec .sheet').count(), 4); await checkCol('mở lại');

  step('Xem nhiều trang và bản in: nền chỉ ở vùng chữ, không tràn xuống chân trang và lên đầu trang');
  await page.click(H + 'nav.tabs button.tab:text-is("Xem")'); await page.locator(H + '.ribbon .rb-btn', { hasText: 'Nhiều trang' }).first().click(); await W.settle(page, 700);
  // bản sao của từng trang (WebKit) cũng phải giữ giãn dòng chính xác
  const lh = await page.evaluate(() => { const z = (e) => e.getBoundingClientRect().width / (e.offsetWidth || 1); return [...document.querySelectorAll('.mpm-sec p, .body-ed p')].filter((e) => /^Khoản (2|4|6)\./.test(e.textContent) && e.getClientRects().length === 1).map((e) => +(e.getBoundingClientRect().height / z(e) / 24).toFixed(2)); });
  expect.ok(lh.length && lh.every((v) => Math.abs(v - Math.round(v)) < 0.02), 'chiều cao đoạn là bội của 24 px: ' + lh);
  await para(7).scrollIntoViewIfNeeded().catch(() => {}); await page.screenshot({ path: join(out, 'gap-shade-mp.png') });
  if (page.context().browser().browserType().name() === 'webkit') return; // chỉ Chromium dựng được PDF
  await page.keyboard.press('ControlOrMeta+p'); await page.waitForSelector('.print-page .big-print'); await page.waitForSelector('.pp-pages .po-page'); await page.click('.print-page .big-print'); await page.waitForFunction(() => window.__poPrint);
  const html = await page.evaluate(() => { const j = window.__poPrint; return typeof j === 'string' ? j : j.html; }), ctx = await browser.newContext(), p2 = await ctx.newPage(); await p2.setContent(html, { waitUntil: 'load' }); await p2.evaluate(() => document.fonts.ready);
  const pdf = join(out, 'gap-shade.pdf'); await p2.pdf({ path: pdf, preferCSSPageSize: true, printBackground: true }); await ctx.close();
  // tỉ lệ hàng điểm ảnh có màu nền: trang 2 chỉ phần cuối vùng chữ, trang 3 chỉ hai dòng đầu và đoạn 8 liền sau; lề trên, lề dưới (2 cm) không có màu
  const bands = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys,subprocess,json,io
from PIL import Image
r=[]
for k in ('2','3'):
    im=Image.open(io.BytesIO(subprocess.run(['pdftoppm','-r','50','-png','-f',k,'-l',k,sys.argv[1]],capture_output=True).stdout)).convert('RGB')
    ys=[y for y in range(im.height) if sum(1 for x in range(80,im.width-60,5) if abs(im.getpixel((x,y))[2]-153)<12 and im.getpixel((x,y))[0]>240)>8]
    r.append([min(ys)/im.height,max(ys)/im.height] if ys else [])
print(json.dumps(r))`, pdf]).toString());
  expect.ok(bands[0].length && bands[0][0] > 0.6 && bands[0][1] < 0.937 && bands[1].length && bands[1][0] > 0.063 && bands[1][1] < 0.25, 'bản in: ' + JSON.stringify(bands));
};
