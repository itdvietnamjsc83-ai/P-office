/* Mở tệp PowerPoint giữ nguyên định dạng gốc (góp ý P2): đọc chữ nhiều định dạng theo chuỗi kế thừa,
   nền, hình theo kiểu chủ đề, nhóm, ảnh cắt, đường có mũi tên; ghi lại giữ XML gốc, chỉ vá phần đã sửa. */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import JSZip from 'jszip';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';
import { plainOf, richFromPlain, bulletTexts } from '../../src/apps/slide/rich';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const SRC = join(OUT, 'fid-src.pptx');
execFileSync('python3', ['-I', join(FIX, 'make_pptx_fid.py'), SRC]);

/** python-pptx đọc lại: chữ, định dạng từng đoạn chữ, cấp đoạn, vị trí */
const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from pptx import Presentation
pr = Presentation(sys.argv[1])
def runs(tf):
  return [[{'t': r.text, 'b': r.font.bold, 'sz': r.font.size.pt if r.font.size else None, 'c': str(r.font.color.rgb) if r.font.color and r.font.color.type is not None and r.font.color.type == 1 else None} for r in p.runs] for p in tf.paragraphs]
out = []
for sl in pr.slides:
  shp = []
  for s in sl.shapes:
    d = {'name': s.name, 'x': s.left, 'y': s.top, 'w': s.width, 'h': s.height, 'id': s.shape_id}
    if s.has_text_frame: d['text'] = s.text_frame.text; d['runs'] = runs(s.text_frame); d['lvl'] = [p.level for p in s.text_frame.paragraphs]
    try: d['prst'] = str(s.auto_shape_type)
    except Exception: pass
    shp.append(d)
  out.append(shp)
print(json.dumps(out, default=str))`, p]).toString());

const slideXml = async (bytes: Uint8Array, n: number) => (await JSZip.loadAsync(bytes)).file(`ppt/slides/slide${n}.xml`)!.async('string');

describe('PPTX giữ nguyên định dạng gốc', () => {
  it('đọc: chữ tiêu đề/nội dung theo kế thừa master → bố cục, dấu đầu dòng hai cấp, đoạn chữ đỏ đậm, nền, hình theo kiểu chủ đề, nhóm, ảnh cắt, mũi tên', async () => {
    const f = await readPptx(readFileSync(SRC));
    const [s1, s2, s3] = f.slides;
    // tiêu đề trang 1: cỡ 44pt (titleStyle), phụ đề xám (tx1 tint 75% → #898989 như PowerPoint)
    const t1 = s1.phRich!.title!.paras[0];
    expect(t1.runs[0].sz).toBe(44);
    expect(s1.phRich!.body!.paras[0].runs[0].color).toBe('#898989');
    expect(s1.phRich!.body!.paras[0].algn).toBe('ctr');
    // nội dung trang 2: cấp 0 có “•”, cấp 1 có “–”, cỡ 32 / 28, đoạn chữ “7%” đỏ đậm
    const b2 = s2.phRich!.body!;
    expect(b2.paras.map((p) => p.lvl)).toEqual([0, 1, 1, 0, 0]);
    expect(bulletTexts(b2)).toEqual(['•', '–', '–', '•', '•']);
    expect(b2.paras[0].runs[0].sz).toBe(32);
    expect(b2.paras[1].runs[0].sz).toBe(28);
    expect(b2.paras[1].marL).toBeGreaterThan(b2.paras[0].marL);
    const red = b2.paras[3].runs.find((r) => r.t === '7%')!;
    expect(red.b).toBe(true); expect(red.color).toBe('#C00000');
    expect(s2.body.split('\n')[1]).toMatch(/^\s+– Miền Bắc: 42%$/);
    // trang 3: nền riêng, hộp văn bản trắng 40pt, hình bo góc/mũi tên chevron tô chuyển sắc theo kiểu chủ đề, chữ trắng theo fontRef
    expect(s3.bgCss).toBe('#1F3A5F');
    const tb = s3.shapes.find((x) => x.kind === 'text')!;
    expect(tb.rich!.paras[0].runs[0]).toMatchObject({ sz: 40, color: '#FFFFFF' });
    const rr = s3.shapes.find((x) => x.prst === 'roundRect')!;
    expect(rr.fillX?.kind).toBe('grad');
    expect(rr.rich!.paras[0].runs[0].color).toBe('#FFFFFF');
    expect(rr.rich!.anchor).toBe('ctr');
    expect(s3.shapes.find((x) => x.prst === 'chevron')).toBeTruthy();
    const grp = s3.shapes.find((x) => x.kids)!;
    expect(grp.kids!.map((k) => k.prst)).toEqual(['ellipse', 'triangle']);
    expect(grp.kids![1].x).toBeGreaterThan(grp.kids![0].x + grp.kids![0].w - 1);
    const pic = s3.shapes.find((x) => x.kind === 'image')!;
    expect(pic.crop?.[0]).toBeCloseTo(0.25, 3);
    const ln = s3.shapes.find((x) => x.kind === 'line')!;
    expect(ln.lineX).toMatchObject({ c: '#FFC000', tail: 'triangle' });
    expect(ln.lineX!.w).toBeGreaterThan(2.5);
    // bố cục có chữ mẫu (để trang mới gõ chữ đúng định dạng của tệp)
    const lay = f.layouts.find((l) => l.id === s2.layout)!;
    expect(lay.phRich?.body?.paras[1].lvl).toBe(1);
  });

  it('ghi lại không sửa: XML hình và chỗ giữ chỗ giữ nguyên, số hiệu hình giữ như cũ; python-pptx và LibreOffice mở được', async () => {
    const buf = readFileSync(SRC);
    const f = await readPptx(buf);
    const bytes = await writePptx(f);
    const out = join(OUT, 'fid-same.pptx'); writeFileSync(out, bytes);
    const a = inspect(SRC), b = inspect(out);
    for (let i = 0; i < a.length; i++) {
      const strip = (l: Record<string, unknown>[]) => l.filter((x) => !/^(Date|Footer|Slide Number)/.test(String(x.name))).map((x) => ({ ...x }));
      expect(strip(b[i])).toEqual(strip(a[i]));
    }
    const x2 = await slideXml(bytes, 2);
    expect(x2).toContain('<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>');
    expect(x2).toMatch(/<a:pPr lvl="1"\/>/);
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, out], { timeout: 120000 });
  });

  it('sửa chữ, di chuyển, đổi màu: chỉ vá phần đã sửa, định dạng còn lại giữ nguyên', async () => {
    const f = await readPptx(readFileSync(SRC));
    const s2 = f.slides[1], s3 = f.slides[2];
    // sửa chữ đoạn đầu ở dàn ý (chữ thường) → định dạng đoạn/đoạn chữ giữ nguyên
    s2.body = s2.body.replace('Doanh thu tăng 18%', 'Doanh thu tăng 20%');
    // sửa trực tiếp trong chữ nhiều định dạng: đổi “7%” thành “9%”, vẫn đỏ đậm
    const r2 = s2.phRich!.body!;
    const p3 = r2.paras[3];
    const edited = { ...r2, paras: r2.paras.map((p, i) => (i === 3 ? { ...p, runs: p.runs.map((r) => (r.t === '7%' ? { ...r, t: '9%' } : r)) } : i === 0 ? richFromPlain(r2, s2.body).paras[0] : p)) };
    s2.phRich = { ...s2.phRich, body: edited }; s2.body = plainOf(edited);
    expect(p3.runs.length).toBe(3);
    // hình bo góc: dời sang phải 50 px; chevron: đổi màu tô
    const rr = s3.shapes.find((x) => x.prst === 'roundRect')!; rr.x += 50;
    const ch = s3.shapes.find((x) => x.prst === 'chevron')!; ch.fill = '#00B050';
    const bytes = await writePptx(f);
    const out = join(OUT, 'fid-edit.pptx'); writeFileSync(out, bytes);
    const a = inspect(SRC), b = inspect(out);
    const body = (l: { name: string; text?: string; runs?: unknown[][]; lvl?: number[] }[]) => l.find((x) => x.text?.startsWith('Doanh thu'))!;
    expect(body(b[1]).text).toContain('Doanh thu tăng 20%');
    expect(body(b[1]).lvl).toEqual(body(a[1]).lvl);
    expect(body(b[1]).runs![3]).toEqual([{ t: 'Chi phí giảm ', b: null, sz: null, c: null }, { t: '9%', b: true, sz: null, c: 'C00000' }, { t: ' nhờ chuyển đổi số', b: null, sz: null, c: null }]);
    const rrA = a[2].find((x: { prst?: string }) => x.prst?.includes('ROUNDED'))!, rrB = b[2].find((x: { prst?: string }) => x.prst?.includes('ROUNDED'))!;
    expect(rrB.x).toBeGreaterThan(rrA.x); expect(rrB.y).toBe(rrA.y); expect(rrB.w).toBe(rrA.w); expect(rrB.text).toBe(rrA.text);
    const x3 = await slideXml(bytes, 3);
    expect(x3).toMatch(/prst="chevron"[\s\S]*?<a:solidFill><a:srgbClr val="00B050"\/><\/a:solidFill>/);
    expect(x3).toContain('<p:style>'); // kiểu chủ đề của hình vẫn giữ (viền, chữ trắng)
    expect(x3).toContain('tailEnd type="triangle"');
    expect(x3).toMatch(/<a:srcRect l="25000"\/>/);
    // mở lại bằng P.Office: chữ đỏ đậm và nền vẫn đúng
    const g = await readPptx(bytes);
    const red = g.slides[1].phRich!.body!.paras[3].runs.find((r) => r.t === '9%')!;
    expect(red).toMatchObject({ b: true, color: '#C00000' });
    expect(g.slides[2].bgCss).toBe('#1F3A5F');
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, out], { timeout: 120000 });
  });
});
