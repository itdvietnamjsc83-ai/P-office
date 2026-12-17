/* L11 (P2): Video và âm thanh như PowerPoint cho Windows.
   Chèn › Video/Âm thanh › … trên máy tính này → hình có ảnh bìa (khung đầu / biểu tượng loa), thanh điều khiển dưới hình đang chọn;
   tab ngữ cảnh Định dạng video + Phát lại (Phát/Tạm dừng, Cắt video, Mờ dần, Âm lượng, Bắt đầu, Phát toàn màn hình, Lặp lại,
   Phát qua các trang chiếu, Phát ở nền); chuột phải theo ngữ cảnh; Alt+P; lưu PPTX như PowerPoint (a:videoFile/a:audioFile r:link,
   p14:media r:embed + trim/fade, p:timing: cMediaNode, playFrom) – python-pptx nhận là hình phương tiện; mở lại giữ đủ tùy chọn;
   trình chiếu: Tự động phát, toàn màn hình, âm thanh phát qua các trang; Theo trình tự bấm: lần bấm kế tiếp mới phát. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const fx = join(__dirname, '..', 'fixtures', 'media');
  await page.goto(baseURL + '#slide:Phuong_tien.pptx');
  await page.waitForSelector('.slide-stage .slide');
  const st = '.slide-stage .slide';
  const tab = (n) => page.locator(`.tabs button:text-is("${n}"):visible`).first().click();
  const rbBtn = (label) => page.locator(`.ribbon button:has(.rb-label:text-is("${label}")):visible`).first();
  const rb = (label) => rbBtn(label).click();
  const startSel = () => page.locator('.ribbon select[aria-label="Bắt đầu"]:visible').first();
  const menuItem = (label) => page.locator(`.pop-menu button:has-text("${label}")`).first();
  const vid = `${st} .media-ov video`;
  const vTime = () => page.$eval(vid, (v) => v.currentTime);
  const save = async (name) => { const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]); const p = join(out, name); await dl.saveAs(p); return p; };
  const py = (code, ...a) => JSON.parse(execFileSync('python3', ['-I', '-c', code, ...a]).toString());

  step('Chèn › Video › Video trên máy tính này… → hình video có ảnh bìa (khung đầu), chọn sẵn; tab Định dạng video + Phát lại; thanh điều khiển dưới hình');
  await tab('Chèn');
  await rb('Video');
  const [fc] = await Promise.all([page.waitForEvent('filechooser'), menuItem('Video trên máy tính này…').click()]);
  await fc.setFiles(join(fx, 'clip.webm'));
  await page.waitForSelector(`${st} .sl-shape.sel .media-ov video`, { state: 'attached' });
  expect.match(await page.$eval(`${st} .sl-shape.sel image`, (e) => e.getAttribute('href')), /^data:image\/png;base64,/, 'ảnh bìa là khung đầu');
  await page.locator('.tabs button:text-is("Định dạng video")').waitFor();
  await page.locator('.tabs button:text-is("Phát lại")').waitFor();
  await page.locator(`${st} .media-bar button[aria-label="Phát"]`).waitFor();

  step('Phát lại › Phát → video chạy, nút thành Tạm dừng; Alt+P tạm dừng (như PowerPoint)');
  await tab('Phát lại');
  await rb('Phát');
  await page.waitForFunction((s) => (document.querySelector(s)?.currentTime ?? 0) > 0.3, vid);
  await rbBtn('Tạm dừng').waitFor();
  await page.locator(`${st} .media-bar button[aria-label="Tạm dừng"]`).waitFor();
  await page.keyboard.press('Alt+p');
  await rbBtn('Phát').waitFor();
  const t1 = await vTime(); await page.waitForTimeout(250);
  expect.equal(await vTime(), t1, 'đã dừng');

  step('Cắt video: bắt đầu 0,50 – kết thúc 1,50; Mờ dần vào 0,25; Bắt đầu = Tự động; Phát toàn màn hình; Lặp lại cho tới khi dừng');
  await rb('Cắt video');
  const TD = '.dlg[aria-label="Cắt video"]';
  await page.waitForSelector(TD);
  await page.fill(`${TD} input[aria-label="Thời điểm bắt đầu"]`, '0,5'); await page.press(`${TD} input[aria-label="Thời điểm bắt đầu"]`, 'Tab');
  await page.fill(`${TD} input[aria-label="Thời điểm kết thúc"]`, '1,5'); await page.press(`${TD} input[aria-label="Thời điểm kết thúc"]`, 'Tab');
  await page.click(`${TD} button:text-is("OK")`);
  await page.waitForSelector(TD, { state: 'detached' });
  await page.fill('.ribbon input[aria-label="Mờ dần vào"]', '0,25'); await page.press('.ribbon input[aria-label="Mờ dần vào"]', 'Enter');
  await startSel().selectOption('Tự động');
  expect.equal(await startSel().inputValue(), 'Tự động');
  await rb('Phát toàn màn hình');
  await rb('Lặp lại cho tới khi dừng');
  expect.ok(await rbBtn('Phát toàn màn hình').evaluate((b) => b.classList.contains('active')) && await rbBtn('Lặp lại cho tới khi dừng').evaluate((b) => b.classList.contains('active')), 'hộp kiểm bật');
  // phát thử sau khi cắt: bắt đầu từ 0,5 s
  await rb('Phát');
  await page.waitForFunction((s) => { const v = document.querySelector(s); return v && !v.paused && v.currentTime >= 0.5; }, vid);
  await rb('Tạm dừng');

  step('Chuột phải video: Phát, Cắt video…, Bắt đầu ›, Âm lượng ›, Lưu phương tiện thành…, Xóa video');
  await page.locator(`${st} .sl-shape.sel`).click({ button: 'right', position: { x: 20, y: 20 } });
  for (const l of ['Phát', 'Cắt video…', 'Bắt đầu', 'Âm lượng', 'Lưu phương tiện thành…', 'Xóa video']) expect.ok(await menuItem(l).count(), 'menu có ' + l);
  await menuItem('Âm lượng').hover();
  await page.locator('.pop-menu button:has-text("Trung bình")').first().click();
  await page.keyboard.press('Escape');

  step('Chèn › Âm thanh › … → biểu tượng loa; tab Phát lại của âm thanh; Phát ở nền = Tự động + Phát qua các trang + Lặp lại + Ẩn khi trình chiếu');
  await tab('Chèn'); await rb('Âm thanh');
  const [fc2] = await Promise.all([page.waitForEvent('filechooser'), menuItem('Âm thanh trên máy tính này…').click()]);
  await fc2.setFiles(join(fx, 'tone.wav'));
  await page.locator('.tabs button:text-is("Định dạng âm thanh")').waitFor();
  expect.deepEqual(await page.$eval(`${st} .sl-shape.sel`, (e) => [e.style.width, e.style.height]), ['48px', '48px']);
  await tab('Phát lại');
  await rbBtn('Phát qua các trang chiếu').waitFor();
  await rb('Phát ở nền');
  for (const l of ['Phát ở nền', 'Phát qua các trang chiếu', 'Lặp lại cho tới khi dừng', 'Ẩn khi trình chiếu']) expect.ok(await rbBtn(l).evaluate((b) => b.classList.contains('active')), l + ' bật');
  expect.equal(await startSel().inputValue(), 'Tự động');

  step('Chuột phải âm thanh › Lưu phương tiện thành… → tải tệp tone.wav; Xóa âm thanh rồi Ctrl+Z trả lại');
  await page.locator(`${st} .sl-shape.sel`).click({ button: 'right', position: { x: 20, y: 20 } });
  const [dl] = await Promise.all([page.waitForEvent('download'), menuItem('Lưu phương tiện thành…').click()]);
  expect.equal(dl.suggestedFilename(), 'tone.wav');
  const nShapes = await page.locator(`${st} .sl-shape`).count();
  await page.locator(`${st} .sl-shape.sel`).click({ button: 'right', position: { x: 20, y: 20 } });
  await menuItem('Xóa âm thanh').click();
  expect.equal(await page.locator(`${st} .sl-shape`).count(), nShapes - 1);
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(([s, n]) => document.querySelectorAll(s).length === n, [`${st} .sl-shape`, nShapes]);
  await page.locator(`${st} .sl-shape:has(audio)`).click({ position: { x: 20, y: 20 } }).catch(() => {});

  step('Lưu PPTX: a:videoFile/a:audioFile + p14:media (trim 500–1500 ms, fade 250 ms), quan hệ video/audio/media, kiểu nội dung, p:timing; python-pptx nhận hình phương tiện');
  const p1 = await save('phuong-tien-e2e.pptx');
  const info = py(`
import sys, json, zipfile, re
from pptx import Presentation
prs = Presentation(sys.argv[1])
kinds = [str(s.shape_type) for s in prs.slides[0].shapes]
z = zipfile.ZipFile(sys.argv[1])
x = z.read('ppt/slides/slide1.xml').decode()
rels = z.read('ppt/slides/_rels/slide1.xml.rels').decode()
ct = z.read('[Content_Types].xml').decode()
tm = re.search(r'<p:timing>.*</p:timing>', x)
print(json.dumps({'kinds': kinds, 'video': '<a:videoFile r:link=' in x, 'audio': '<a:audioFile r:link=' in x,
  'trim': re.findall(r'<p14:trim[^>]*/>', x), 'fade': re.findall(r'<p14:fade[^>]*/>', x),
  'relTypes': sorted(set(re.findall(r'relationships/(video|audio|media)"', rels))), 'media': sorted(n for n in z.namelist() if re.match(r'ppt/media/media\\d+\\.', n)),
  'ct': [e for e in ('webm', 'wav') if 'Extension="%s"' % e in ct],
  'timing': tm.group(0) if tm else ''}))`, p1);
  expect.ok(info.kinds.filter((k) => /MEDIA/.test(k)).length === 1 && info.kinds.some((k) => /PICTURE/.test(k)), 'python-pptx: video là MEDIA (thư viện không có kiểu âm thanh) ' + info.kinds.join());
  expect.ok(info.video && info.audio);
  expect.deepEqual(info.trim, ['<p14:trim st="500" end="1500"/>']);
  expect.deepEqual(info.fade, ['<p14:fade inDur="250"/>']);
  expect.deepEqual(info.relTypes, ['audio', 'media', 'video']);
  expect.ok(info.media.some((n) => n.endsWith('.webm')) && info.media.some((n) => n.endsWith('.wav')), info.media.join());
  expect.deepEqual(info.ct, ['webm', 'wav']);
  expect.match(info.timing, /<p:video fullScrn="1"><p:cMediaNode vol="50000"><p:cTn id="\d+" repeatCount="indefinite" fill="hold"/);
  expect.match(info.timing, /<p:audio><p:cMediaNode vol="100000" numSld="999" showWhenStopped="0">/);
  expect.equal((info.timing.match(/cmd="playFrom\(0\.0\)"/g) ?? []).length, 2, 'hai phương tiện Tự động');
  expect.match(info.timing, /nodeType="interactiveSeq"/, 'bấm vào video: Phát/Tạm dừng');

  step('Mở lại tệp: giữ ảnh bìa, cắt, mờ dần, Bắt đầu Tự động, Lặp lại, Phát toàn màn hình; lưu lại không đổi thì giữ nguyên p:timing');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.keyboard.press('ControlOrMeta+o')]);
  await ch.setFiles(p1);
  await page.waitForSelector('.doc-tab:has-text("phuong-tien-e2e.pptx")');
  const st2 = '.doc-host:not([hidden]) .slide-stage .slide';
  await page.waitForSelector(`${st2} .media-ov video`, { state: 'attached' });
  await page.locator(`${st2} .sl-shape:has(.media-ov video)`).click({ position: { x: 20, y: 20 } });
  await tab('Phát lại');
  expect.equal(await startSel().inputValue(), 'Tự động');
  expect.equal(await page.locator('.ribbon input[aria-label="Mờ dần vào"]:visible').inputValue(), '0,25');
  for (const l of ['Phát toàn màn hình', 'Lặp lại cho tới khi dừng']) expect.ok(await rbBtn(l).evaluate((b) => b.classList.contains('active')), l + ' giữ sau khi mở lại');
  const p2 = await save('phuong-tien-e2e-2.pptx');
  const same = py(`
import sys, json, zipfile, re
t = [re.search(r'<p:timing>.*</p:timing>', zipfile.ZipFile(p).read('ppt/slides/slide1.xml').decode()).group(0) for p in sys.argv[1:3]]
print(json.dumps(t[0] == t[1]))`, p1, p2);
  expect.ok(same, 'p:timing giữ nguyên khi không sửa');

  step('Trình chiếu (F5): video Tự động phát toàn màn hình, âm thanh phát ở nền (ẩn biểu tượng); bấm vào video thì tạm dừng');
  await page.locator('.doc-host:not([hidden]) .thumbs .thumb').first().click();
  await page.keyboard.press('F5');
  await page.waitForSelector('.show .media-show video');
  await page.waitForFunction(() => { const v = document.querySelector('.show .media-show video'); return v && !v.paused && v.currentTime >= 0.5; }, null, { timeout: 8000 });
  const box = await page.$eval('.show .media-show.playing', (e) => [e.offsetWidth, e.offsetHeight]);
  expect.ok(box[0] > 900, 'toàn màn hình (phủ cả trang chiếu): ' + box);
  await page.waitForFunction(() => { const a = document.querySelector('.show audio[data-across]'); return a && !a.paused; });
  expect.deepEqual(await page.$$eval('.show .media-show', (l) => l.map((e) => [!!e.querySelector('video'), getComputedStyle(e).visibility])), [[true, 'visible'], [false, 'hidden']], 'biểu tượng loa ẩn khi trình chiếu');
  await page.locator('.show .media-show.playing').click({ position: { x: 200, y: 200 } });
  await page.waitForFunction(() => document.querySelector('.show .media-show video')?.paused);
  expect.ok(await page.$('.show'), 'bấm vào video không chuyển trang');
  await page.keyboard.press('Escape');
  await page.waitForSelector('.show', { state: 'detached' });

  step('Bắt đầu = Theo trình tự bấm: vào trình chiếu video chưa phát; → (bấm tiếp) mới phát, vẫn ở trang 1; → nữa sang trang 2, âm thanh nền vẫn phát');
  await page.locator('.doc-host:not([hidden]) .thumbs .thumb').first().click();
  await page.keyboard.press('ControlOrMeta+m');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .thumbs .thumb').length === 2);
  await page.locator('.doc-host:not([hidden]) .thumbs .thumb').first().click();
  await page.locator(`${st2} .sl-shape:has(.media-ov video)`).click({ position: { x: 20, y: 20 } });
  await tab('Phát lại');
  await startSel().selectOption('Theo trình tự bấm');
  await rb('Phát toàn màn hình');
  await page.keyboard.press('F5');
  await page.waitForSelector('.show .media-show video');
  await page.waitForTimeout(600);
  expect.ok(await page.$eval('.show .media-show video', (v) => v.paused), 'chưa phát khi vào trang');
  await page.keyboard.press('ArrowRight');
  await page.waitForFunction(() => { const v = document.querySelector('.show .media-show video'); return v && !v.paused; });
  expect.ok(await page.$eval('.show audio[data-across]', (a) => !a.paused), 'âm thanh nền đang phát');
  await page.keyboard.press('ArrowRight');
  await page.waitForSelector('.show .media-show video', { state: 'detached' });
  await page.waitForTimeout(300);
  expect.ok(await page.$eval('.show audio[data-across]', (a) => !a.paused), 'Phát qua các trang chiếu: sang trang 2 âm thanh vẫn phát');
  await page.keyboard.press('Escape');
  await page.waitForSelector('.show', { state: 'detached' });
  await page.screenshot({ path: join(out, 'slide-media.png') });
};
