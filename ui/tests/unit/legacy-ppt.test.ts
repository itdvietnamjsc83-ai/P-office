/* Mở bản trình bày PowerPoint 97–2003 (.ppt): chuyển sang PPTX rồi đọc như tệp .pptx (góp ý 18/12/2026). */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pptToPptx } from '../../src/apps/slide/ppt-read';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';
import { isCfb } from '../../src/apps/ooxml/cfb';

const load = async () => {
  const b = readFileSync(join(__dirname, '../fixtures/legacy/sample.ppt'));
  const ab = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  expect(isCfb(new Uint8Array(ab, 0, 8))).toBe(true);
  return readPptx((await pptToPptx(ab)).pptx);
};

describe('Mở bản trình bày PowerPoint 97–2003 (.ppt)', () => {
  it('đọc trang chiếu, tiêu đề, gạch đầu dòng nhiều cấp, hình màu có chữ, ảnh, nền, kích thước trang', async () => {
    const x = await load();
    expect(x.slides.length).toBe(3);
    expect(x.canvas.w / x.canvas.h).toBeCloseTo(4 / 3, 2); // 10 × 7,5 inch
    const s1 = x.slides[0] as unknown as { title: string; body: string };
    expect(s1.title).toBe('BÁO CÁO DỰ ÁN');
    expect(s1.body).toContain('Chuyển đổi số 2026');
    const s2 = x.slides[1];
    expect((s2 as unknown as { title: string }).title).toBe('Nội dung chính');
    const body = s2.shapes.find((h) => h.rich?.paras.some((p) => p.runs.some((r) => r.t === 'Hạ tầng máy chủ')))!;
    const lv = body.rich!.paras.map((p) => [p.runs.map((r) => r.t).join(''), p.lvl, !!p.bu]);
    expect(lv).toEqual([['Hiện trạng hệ thống', 0, true], ['Hạ tầng máy chủ', 1, true], ['Phần mềm nghiệp vụ', 1, true], ['Giải pháp đề xuất', 0, true]]);
    const s3 = x.slides[2];
    const box = s3.shapes.find((h) => h.rich?.paras[0]?.runs[0]?.t === 'Khối xử lý')!;
    expect(box.fill.toUpperCase()).toBe('#1F4E79');
    const r0 = box.rich!.paras[0].runs[0];
    expect([r0.b, r0.sz, r0.color.toUpperCase()]).toEqual([true, 24, '#FFFFFF']);
    expect(s3.shapes.some((h) => h.fill.toUpperCase() === '#C00000')).toBe(true);
    const img = s3.shapes.find((h) => h.kind === 'image')!;
    expect(img.src).toMatch(/^data:image\/png/);
    const tx = s3.shapes.find((h) => h.rich?.paras[0]?.runs[0]?.t === 'Chữ nghiêng xanh')!.rich!.paras[0].runs[0];
    expect([tx.i, tx.sz, tx.color.toUpperCase()]).toEqual([true, 20, '#0070C0']);
    expect(JSON.stringify(s3)).toMatch(/FFF2CC/i); // nền trang 3
  });
  it('lưu lại thành .pptx rồi mở lại vẫn đủ trang, chữ, ảnh', async () => {
    const x = await load();
    const bytes = await writePptx({ slides: x.slides, master: x.master, layouts: x.layouts, hf: x.hf, title: 'sample', keep: x.keep, objs: x.objs, layoutParts: x.layoutParts, masterPart: x.masterPart, size: x.size, scale: x.scale, offX: x.offX, offY: x.offY, canvas: x.canvas });
    const y = await readPptx(bytes);
    expect(y.slides.length).toBe(3);
    expect((y.slides[0] as unknown as { title: string }).title).toBe('BÁO CÁO DỰ ÁN');
    expect(y.slides[2].shapes.some((h) => h.kind === 'image' && /^data:image\/png/.test(h.src ?? ''))).toBe(true);
    expect(y.slides[2].shapes.some((h) => h.rich?.paras[0]?.runs[0]?.t === 'Khối xử lý')).toBe(true);
  });
});
