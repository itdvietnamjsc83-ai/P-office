/* Mở tệp PowerPoint giữ nguyên định dạng gốc (góp ý P2) và sửa đúng ngữ cảnh PowerPoint:
   gõ trong chỗ giữ chỗ giữ định dạng đoạn chữ, Ctrl+B, Enter tạo đoạn mới có dấu đầu dòng, nút Dấu đầu dòng,
   bấm đúp hình để sửa chữ trong hình, lưu → python-pptx đọc lại đúng định dạng. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  const src = join(out, 'fid-e2e.pptx');
  execFileSync('python3', ['-I', join(fixtures, 'make_pptx_fid.py'), src]);
  await page.goto(baseURL);
  step('mở tệp: tiêu đề 44pt, phụ đề xám #898989, nội dung có dấu • và –, chữ “7%” đỏ đậm, nền tối, hình bo góc tô chuyển sắc, nhóm, ảnh cắt');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await chooser.setFiles(src);
  await page.waitForFunction(() => document.querySelectorAll('.thumbs .thumb').length === 3, null, { timeout: 10000 });
  const stage = '.slide-stage .slide';
  /** bấm vào vùng trống quanh trang chiếu (ra ngoài khung chữ) */
  const clickOut = async () => { const b = await page.locator('.slide-stage').first().boundingBox(); await page.mouse.click(b.x + 6, b.y + b.height - 6); };
  const runStyle = (sel) => page.$eval(sel, (e) => { const c = getComputedStyle(e); return { fs: c.fontSize, color: c.color, fw: c.fontWeight }; });
  expect.ok(Math.abs(parseFloat((await runStyle(`${stage} .sl-ph .rt span`)).fs) - 44) < 0.05, 'tiêu đề 44pt');
  const sub = await page.$$eval(`${stage} .sl-ph .rt span`, (els) => els.map((e) => getComputedStyle(e).color));
  expect.ok(sub.includes('rgb(137, 137, 137)'), 'phụ đề xám: ' + sub.join(','));
  await page.click('.thumbs .thumb >> nth=1');
  await page.waitForFunction(() => /Trang chiếu 2\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  const bus = await page.$$eval(`${stage} .sl-ph .rt-p`, (els) => els.map((e) => e.getAttribute('data-bu')).filter(Boolean));
  expect.deepEqual(bus, ['•', '–', '–', '•', '•']);
  const red = await page.$$eval(`${stage} .sl-ph .rt span`, (els) => els.filter((e) => e.textContent === '7%').map((e) => { const c = getComputedStyle(e); return [c.color, c.fontWeight]; }));
  expect.deepEqual(red, [['rgb(192, 0, 0)', '700']]);
  await page.click('.thumbs .thumb >> nth=2');
  await page.waitForFunction(() => /Trang chiếu 3\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  expect.match(await page.$eval(stage, (e) => getComputedStyle(e).backgroundColor), /rgb\(31, 58, 95\)/);
  expect.ok(await page.$(`${stage} .sl-shape svg linearGradient`), 'hình tô chuyển sắc');
  expect.equal(await page.$$eval(`${stage} .sl-shape .sl-kid`, (els) => els.length), 2);
  expect.ok(await page.$(`${stage} .sl-shape svg image[x^="-"]`), 'ảnh cắt trái');
  expect.ok(await page.$(`${stage} .sl-shape svg marker`), 'mũi tên ở đầu đường');

  step('trang 2: gõ thêm ở cuối đoạn có chữ đỏ, Enter tạo đoạn mới có dấu •, bôi đen chữ rồi Ctrl+B');
  await page.click('.thumbs .thumb >> nth=1');
  await page.waitForFunction(() => /Trang chiếu 2\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  const p3 = page.locator(`${stage} .sl-ph`).nth(1).locator('.rt-p').nth(3);
  const box = await p3.boundingBox();
  await page.mouse.click(box.x + box.width - 3, box.y + box.height / 2);
  await page.keyboard.press('End');
  await page.keyboard.type(' ngay');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Bổ sung ý mới');
  await page.keyboard.press('Shift+Home');
  await page.keyboard.press('ControlOrMeta+b');
  await clickOut(); // bấm ra ngoài: ghi phần vừa sửa
  await page.waitForSelector('.doc-tab:has-text("•")');
  const bus2 = await page.$$eval(`${stage} .sl-ph .rt-p`, (els) => els.map((e) => e.getAttribute('data-bu')).filter(Boolean));
  expect.deepEqual(bus2, ['•', '–', '–', '•', '•', '•']);
  const red2 = await page.$$eval(`${stage} .sl-ph .rt span`, (els) => els.filter((e) => e.textContent === '7%').map((e) => getComputedStyle(e).color));
  expect.deepEqual(red2, ['rgb(192, 0, 0)']);

  step('trang 3: bấm đúp hình bo góc để sửa chữ; chữ trắng giữ nguyên; bấm ra ngoài');
  await page.click('.thumbs .thumb >> nth=2');
  await page.waitForFunction(() => /Trang chiếu 3\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  const rr = page.locator(`${stage} .sl-shape`).filter({ hasText: 'Hình bo góc có chữ' });
  await rr.dblclick();
  await page.waitForSelector(`${stage} .sl-shape .rt[contenteditable="true"]`);
  await page.keyboard.press('End');
  await page.keyboard.type(' (đã sửa)');
  await clickOut();
  await page.waitForFunction((sel) => [...document.querySelectorAll(sel)].some((e) => e.textContent.includes('(đã sửa)')), `${stage} .sl-shape .rt`);
  expect.equal(await page.$eval(`${stage} .sl-shape .rt span`, (e) => getComputedStyle(e).color).catch(() => ''), 'rgb(255, 255, 255)');

  step('trang 2: chọn cả khung nội dung (bấm rồi Esc) → nút Dấu đầu dòng bỏ dấu của mọi đoạn (như PowerPoint), bấm lại thì có lại');
  await page.click('.thumbs .thumb >> nth=1');
  await page.waitForFunction(() => /Trang chiếu 2\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  await page.locator(`${stage} .sl-ph`).nth(1).locator('.rt-p').nth(0).click();
  await page.keyboard.press('Escape');
  await page.click('.ribbon button[title^="Dấu đầu dòng"]');
  const bodyParas = (sel) => [...document.querySelectorAll(sel)[1].querySelectorAll('.rt-p')];
  await page.waitForFunction(`(${bodyParas})('${stage} .sl-ph').every((e) => !e.getAttribute('data-bu'))`);
  await page.click('.ribbon button[title^="Dấu đầu dòng"]');
  await page.waitForFunction(`(${bodyParas})('${stage} .sl-ph').filter((e) => e.textContent.trim()).every((e) => e.getAttribute('data-bu') === '•')`);
  step('Ctrl+Z hai lần trả lại dấu gốc (• cấp 1, – cấp 2)');
  await page.keyboard.press('ControlOrMeta+z'); await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(`(${bodyParas})('${stage} .sl-ph').map((e) => e.getAttribute('data-bu')).filter(Boolean).join('') === '•––•••'`);

  step('Ctrl+S → python-pptx: chữ mới in đậm, “7%” vẫn đỏ đậm, đoạn cấp 2 giữ nguyên, chữ trong hình bo góc đã sửa, hình vẫn bo góc');
  await clickOut();
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'fid-e2e-saved.pptx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from pptx import Presentation
pr = Presentation(sys.argv[1])
s2 = pr.slides[1]; body = [sh for sh in s2.placeholders if sh.placeholder_format.idx == 1][0]
paras = [{'lvl': p.level, 'runs': [[r.text, r.font.bold, str(r.font.color.rgb) if r.font.color and r.font.color.type == 1 else None] for r in p.runs]} for p in body.text_frame.paragraphs]
rr = [sh for sh in pr.slides[2].shapes if sh.has_text_frame and 'bo góc' in sh.text_frame.text][0]
print(json.dumps({'paras': paras, 'rr': rr.text_frame.text, 'prst': str(rr.auto_shape_type), 'style': rr._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}style') is not None}))`, saved]).toString());
  expect.deepEqual(j.paras.map((p) => p.lvl), [0, 1, 1, 0, 0, 0]);
  const p4 = j.paras[3].runs;
  expect.ok(p4.some((r) => r[0] === '7%' && r[1] === true && r[2] === 'C00000'), '7% đỏ đậm: ' + JSON.stringify(p4));
  expect.match(p4.map((r) => r[0]).join(''), /nhờ chuyển đổi số ngay$/);
  expect.equal(j.paras[4].runs.map((r) => r[0]).join(''), 'Bổ sung ý mới');
  expect.ok(j.paras[4].runs.every((r) => r[1] === true), 'đoạn mới in đậm: ' + JSON.stringify(j.paras[4]));
  expect.equal(j.rr, 'Hình bo góc có chữ (đã sửa)');
  expect.match(j.prst, /ROUNDED_RECTANGLE/);
  expect.ok(j.style, 'hình giữ kiểu chủ đề p:style');
  execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', out, saved], { timeout: 120000 });
};
