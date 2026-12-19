/* L11: video/âm thanh – ghi PPTX như PowerPoint (videoFile/audioFile + p14:media, cMediaNode, playFrom), đọc lại đủ tùy chọn;
   mở lại rồi lưu không sửa thì giữ nguyên p:timing; đổi tùy chọn thì viết lại. */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';
import { defaultMaster, makeLayouts, newTransition, uid, type SlideT, type Shape } from '../../src/apps/slide/model';
import { newMedia, fmtTime, parseSec, readP14, p14MediaXml } from '../../src/apps/slide/media';

const FIX = join(__dirname, '..', 'fixtures', 'media');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const hf = { date: false, dateAuto: true, dateFixed: '', num: true, footer: false, footerText: '', notOnTitle: true };
const S = (p: Partial<SlideT> & { title: string }): SlideT => ({ id: uid(), layout: 'content', body: '', body2: '', notes: '', shapes: [], anims: [], transition: newTransition(), ...p });
const dataUrl = (file: string, mime: string) => `data:${mime};base64,${readFileSync(join(FIX, file)).toString('base64')}`;
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file('ppt/slides/slide1.xml')!.async('string');

describe('PPTX video/âm thanh (L11)', () => {
  const video: Shape = { id: 'v1', kind: 'image', x: 200, y: 100, w: 480, h: 270, fill: 'transparent', stroke: 'transparent', name: 'clip.webm', src: PNG,
    media: { ...newMedia('video', dataUrl('clip.webm', 'video/webm'), 'video/webm', 'clip.webm', 2), start: 'auto', vol: 50, loop: true, full: true, trimSt: 0.5, trimEnd: 1.5, fadeIn: 0.25 } };
  const audio: Shape = { id: 'a1', kind: 'image', x: 800, y: 400, w: 48, h: 48, fill: 'transparent', stroke: 'transparent', name: 'tone.wav', src: PNG,
    media: { ...newMedia('audio', dataUrl('tone.wav', 'audio/wav'), 'audio/wav', 'tone.wav', 2), start: 'seq', across: true, hide: true, rewind: true, mute: true } };
  const model = () => ({ slides: [S({ title: 'Phương tiện', layout: 'titleOnly', shapes: [video, audio] }), S({ title: 'Trang 2' })], master: { ...defaultMaster }, layouts: makeLayouts(), hf, title: 'Phương tiện' });

  it('ghi đúng cấu trúc PowerPoint và đọc lại đủ tùy chọn', async () => {
    const bytes = await writePptx(model());
    writeFileSync(join(OUT, 'media.pptx'), bytes);
    const x = await slideXml(bytes);
    expect(x).toMatch(/<a:videoFile r:link="rId\d+"\/>/); expect(x).toMatch(/<a:audioFile r:link="rId\d+"\/>/);
    expect(x).toContain('<p14:trim st="500" end="1500"/>'); expect(x).toContain('<p14:fade inDur="250"/>');
    expect(x).toContain('action="ppaction://media"');
    // Tự động: nhóm đầu bắt đầu khi vào trang (delay indefinite + onBegin như PowerPoint); Theo trình tự bấm: nhóm bấm
    expect(x).toMatch(/<p:cond delay="indefinite"\/><p:cond evt="onBegin" delay="0"><p:tn val="2"\/><\/p:cond>/);
    expect(x).toMatch(/nodeType="afterEffect"[^]*?cmd="playFrom\(0\.0\)"/);
    expect(x).toMatch(/nodeType="clickEffect"[^]*?cmd="playFrom\(0\.0\)"/);
    expect(x).toContain('<p:video fullScrn="1"><p:cMediaNode vol="50000">');
    expect(x).toMatch(/<p:audio><p:cMediaNode vol="100000" mute="1" numSld="999" showWhenStopped="0"><p:cTn id="\d+" fill="remove"/);
    // cTn đánh số tăng dần theo thứ tự trong tài liệu
    const ids = [...x.matchAll(/<p:cTn id="(\d+)"/g)].map((m) => +m[1]);
    expect(ids).toEqual(ids.map((_v, i) => i + 1));
    const f = await readPptx(bytes);
    const [v, a] = [f.slides[0].shapes.find((s) => s.media?.type === 'video')!, f.slides[0].shapes.find((s) => s.media?.type === 'audio')!];
    expect(v.media).toMatchObject({ start: 'auto', vol: 50, loop: true, full: true, trimSt: 0.5, trimEnd: 1.5, fadeIn: 0.25, mime: 'video/webm' });
    expect(a.media).toMatchObject({ start: 'seq', across: true, hide: true, rewind: true, mute: true, mime: 'audio/wav' });
    expect(v.media!.src).toBe(video.media!.src);
    // mở lại rồi lưu không sửa: giữ nguyên p:timing; đổi Bắt đầu thì viết lại
    const again = await writePptx({ ...f, slides: f.slides });
    const tm = (s: string) => s.match(/<p:timing>.*<\/p:timing>/s)![0];
    expect(tm(await slideXml(again))).toBe(tm(x));
    const changed = f.slides.map((s, i) => (i ? s : { ...s, shapes: s.shapes.map((sh) => (sh.media?.type === 'audio' ? { ...sh, media: { ...sh.media, start: 'auto' as const } } : sh)) }));
    const x3 = await slideXml(await writePptx({ ...f, slides: changed }));
    expect(x3).toMatch(/nodeType="withEffect"[^]*?cmd="playFrom/);
    expect(x3).not.toMatch(/nodeType="clickEffect"[^]*?cmd="playFrom/);
  });

  it('thời gian kiểu PowerPoint và p14 trim/fade', () => {
    expect(fmtTime(65.5)).toBe('01:05,50');
    expect(parseSec('1,25')).toBe(1.25); expect(parseSec('00:02,5')).toBe(2.5);
    const m = { ...newMedia('video', 'data:video/webm;base64,AA', 'video/webm'), trimSt: 1, fadeOut: 0.5 };
    const xml = p14MediaXml(m, 'rId9');
    expect(xml).toContain('<p14:trim st="1000"/>');
    const doc = new DOMParser().parseFromString(`<r xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${xml}</r>`, 'application/xml');
    const el = doc.getElementsByTagNameNS('http://schemas.microsoft.com/office/powerpoint/2010/main', 'media')[0];
    expect(readP14(el)).toMatchObject({ trimSt: 1, fadeOut: 0.5 });
  });
});
