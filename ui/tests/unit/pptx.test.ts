/* Kiểm thử bộ đọc/ghi PPTX của Slide trên tệp mẫu tests/fixtures/sample1.pptx (sinh bằng python-pptx) */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';
import { defaultMaster, makeLayouts, newAnim, newTransition, uid, type SlideT } from '../../src/apps/slide/model';

const FIX = join(__dirname, '..', 'fixtures');
const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
if (!existsSync(join(FIX, 'sample1.pptx'))) execFileSync('python3', ['-I', join(FIX, 'make_pptx.py')]);

const inspect = (p: string) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from pptx import Presentation
from pptx.util import Emu
pr = Presentation(sys.argv[1])
def shp(s):
  d = {'name': s.name, 'type': str(s.shape_type), 'text': s.text_frame.text if s.has_text_frame else None,
       'ph': s.placeholder_format.type.__str__() if s.is_placeholder else None,
       'table': s.has_table, 'chart': s.has_chart, 'pic': s.shape_type is not None and 'PICTURE' in str(s.shape_type),
       'x': s.left, 'y': s.top, 'w': s.width, 'h': s.height}
  try: d['prst'] = str(s.auto_shape_type)
  except Exception: pass
  return d
out = {
  'size': [pr.slide_width, pr.slide_height],
  'slides': [{
     'layout': sl.slide_layout.name, 'hidden': sl._element.get('show') == '0',
     'title': sl.shapes.title.text if sl.shapes.title else None,
     'shapes': [shp(s) for s in sl.shapes],
     'notes': sl.notes_slide.notes_text_frame.text if sl.has_notes_slide else '',
     'transition': [e.tag.split('}')[1] for e in sl._element.iter() if e.tag.endswith('}transition')][:1],
     'timing': len([e for e in sl._element.iter() if e.tag.endswith('}cTn')]),
  } for sl in pr.slides],
  'layouts': [l.name for l in pr.slide_layouts],
  'sections': [(s.get('name'), len(s.findall('.//{*}sldId'))) for s in pr.part._element.iter() if s.tag.endswith('}section')],
  'title': pr.core_properties.title,
}
print(json.dumps(out, default=str))`, p]).toString());

describe('PPTX đọc', () => {
  it('đọc đủ slide, tiêu đề, nội dung hai cấp, hình khối, ảnh, bảng/biểu đồ giữ nguyên, ghi chú, slide ẩn, phần, chuyển tiếp, bố cục, master', async () => {
    const f = await readPptx(readFileSync(join(FIX, 'sample1.pptx')));
    expect(f.slides).toHaveLength(6);
    expect(f.title).toBe('Bài trình chiếu mẫu');
    expect(f.size.cy).toBe(6858000); expect(f.size.cx).toBeGreaterThan(12190000);
    const [s1, s2, s3, s4, s5, s6] = f.slides;
    expect(s1.title).toBe('BÁO CÁO TỔNG KẾT 2026');
    expect(s1.body).toContain('P.OFFICE – bộ phần mềm văn phòng');
    expect(s1.notes).toContain('Chào hỏi');
    expect(f.layouts.find((l) => l.id === s1.layout)?.kind).toBe('title');
    // nội dung hai cấp
    expect(s2.title).toBe('Kết quả chính');
    expect(s2.body.split('\n')[0]).toBe('Hoàn thành khung giao diện');
    expect(s2.body.split('\n')[1]).toMatch(/^\s+[–-] Ribbon đủ tab/);
    expect(s2.body.split('\n')[2]).toBe('Gõ tiếng Việt ổn định');
    // hình khối
    const kinds = s2.shapes.map((x) => x.kind);
    expect(kinds).toEqual(expect.arrayContaining(['rect', 'ellipse', 'arrow', 'star', 'text']));
    const rect = s2.shapes.find((x) => x.kind === 'rect')!;
    expect(rect.fill.toUpperCase()).toBe('#FBEAF1'); expect(rect.stroke.toUpperCase()).toBe('#9D174D'); expect(rect.text).toBe('Ghi chú nổi bật');
    expect(s2.shapes.find((x) => x.kind === 'ellipse')?.fill.toUpperCase()).toBe('#3C81B5');
    expect(rect.x).toBeGreaterThan(0); expect(rect.w).toBeGreaterThan(50);
    expect(s2.shapes.find((x) => x.kind === 'text')?.text).toContain('Hộp văn bản tự do');
    expect(s2.transition.type).toBe('Đẩy'); expect(s2.transition.dir).toBe('right'); expect(s2.transition.dur).toBeCloseTo(0.8, 1); expect(s2.transition.after).toBe(5);
    // hai cột + ảnh + bảng
    expect(s3.body2).toContain('Khoảng 120 hàm'); expect(s3.body).toContain('Mục lục tự cập nhật');
    const img = s3.shapes.find((x) => x.kind === 'image')!;
    expect(img.src).toMatch(/^data:image\/png;base64,/);
    // bảng đọc thành bảng sửa được (3.9), vẫn giữ XML gốc để ghi lại nếu không sửa
    const tbl = s3.shapes.find((x) => x.kind === 'table')!;
    expect(tbl.rows).toEqual([['Hạng mục', 'Kế hoạch', 'Thực hiện'], ['Writer', '100', '95'], ['Sheet', '100', '90']]); expect(tbl.hdr).toBe(true); expect(tbl.kobj).toBeTruthy(); expect(f.objs[tbl.kobj!]).toContain('a:tbl');
    // biểu đồ đọc thành biểu đồ P.Office
    const chart = s4.shapes.find((x) => x.kind === 'chart')!;
    expect(chart.chart?.type).toBe('col'); expect(chart.chart?.cats).toEqual(['Q1', 'Q2', 'Q3', 'Q4']); expect(chart.chart?.series[0]).toEqual({ name: 'Tiến độ', values: [20, 45, 70, 95] }); expect(f.objs[chart.kobj!]).toContain('graphicFrame');
    expect(f.unsupported.some((u) => /Bảng|Biểu đồ/.test(u))).toBe(false);
    // ghi chú, ẩn, phần
        expect(s5.hidden).toBe(true);
    expect(f.layouts.find((l) => l.id === s6.layout)?.kind).toBe('section');
    expect(f.slides.filter((x) => x.section).map((x) => x.section)).toEqual(['Mở đầu', 'Kết quả', 'Định hướng']);
    // master
    expect(f.master.titleFont).toBeTruthy(); expect(f.master.bodyFont).toBeTruthy();
    expect(f.master.bg).toMatch(/^#/);
    expect(f.layouts.length).toBeGreaterThanOrEqual(5);
    expect(f.keep).toBeTruthy();
  });
});

describe('PPTX ghi', () => {
  it('ghi lại tệp đã mở: giữ bảng, biểu đồ, ghi chú, slide ẩn, phần; python-pptx và LibreOffice mở được', async () => {
    const f = await readPptx(readFileSync(join(FIX, 'sample1.pptx')));
    f.slides[0].title = 'BÁO CÁO TỔNG KẾT 2026 (đã sửa)';
    f.slides[1].shapes.find((x) => x.kind === 'rect')!.text = 'Hộp mới';
    f.slides[1].notes = 'Ghi chú đã sửa';
    f.slides.push({ id: uid(), layout: f.slides[1].layout, title: 'Slide thêm mới', body: 'Dòng một\n  – Dòng con', body2: '', notes: '', shapes: [], anims: [newAnim('body', 'in', 'Bay vào')], transition: newTransition('Mờ dần'), section: 'Phần thêm' });
    const bytes = await writePptx(f);
    const out = join(OUT, 'sample1-resaved.pptx');
    writeFileSync(out, bytes);
    const j = inspect(out);
    expect(j.slides).toHaveLength(7);
    expect(j.slides[0].title).toBe('BÁO CÁO TỔNG KẾT 2026 (đã sửa)');
    expect(j.slides[1].shapes.some((s: { text: string }) => s.text === 'Hộp mới')).toBe(true);
    expect(j.slides[1].notes).toBe('Ghi chú đã sửa');
    expect(j.slides[1].transition).toEqual(['transition']);
    expect(j.slides[2].shapes.some((s: { table: boolean }) => s.table)).toBe(true);
    expect(j.slides[2].shapes.some((s: { pic: boolean }) => s.pic)).toBe(true);
    expect(j.slides[3].shapes.some((s: { chart: boolean }) => s.chart)).toBe(true);
    expect(j.slides[4].hidden).toBe(true);
    expect(j.slides[6].title).toBe('Slide thêm mới');
    expect(j.slides[6].timing).toBeGreaterThan(3);
    expect(j.sections.map((s: [string, number]) => s[0])).toEqual(['Mở đầu', 'Kết quả', 'Định hướng', 'Phần thêm']);
    expect(j.title).toBe('Bài trình chiếu mẫu');
    // đọc lại bằng P.Office
    const again = await readPptx(bytes);
    expect(again.slides).toHaveLength(7);
    expect(again.slides[3].shapes.find((x) => x.kind === 'chart')?.chart?.series[0].values).toEqual([20, 45, 70, 95]);
    // LibreOffice
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, out], { timeout: 120000 });
    const txt = execFileSync('pdftotext', [join(OUT, 'sample1-resaved.pdf'), '-']).toString();
    expect(txt.replace(/\s+/g, ' ')).toContain('(đã sửa)'); expect(txt).toContain('Slide thêm mới'); expect(txt).toContain('Hộp mới');
  });
  it('ghi tệp mới từ mô hình P.Office: master, bố cục, chuyển tiếp, hiệu ứng, chân trang', async () => {
    const master = { ...defaultMaster }; const layouts = makeLayouts();
    const shape = { id: uid(), kind: 'rect' as const, x: 600, y: 300, w: 260, h: 140, fill: '#fbeaf1', stroke: '#9D174D', text: 'Hình chữ nhật', name: 'Hình chữ nhật 1' };
    const slides: SlideT[] = [
      { id: uid(), layout: 'title', title: 'BÁO CÁO', body: 'P.OFFICE', body2: '', notes: 'Ghi chú mở đầu', shapes: [], anims: [], transition: newTransition('Mờ dần'), section: 'Mở đầu' },
      { id: uid(), layout: 'content', title: 'Kết quả', body: '• Một\n• Hai\n  – Hai a', body2: '', notes: '', shapes: [shape, { id: uid(), kind: 'ellipse', x: 100, y: 380, w: 120, h: 120, fill: '#0F766E', stroke: '#0F766E', text: '', name: 'Elip' }], anims: [{ ...newAnim('body', 'in', 'Bay vào'), byPara: true }, { ...newAnim(shape.id, 'in', 'Thu phóng'), start: 'after' }], transition: { ...newTransition('Đẩy'), dir: 'right' } },
      { id: uid(), layout: 'two', title: 'Hai cột', body: 'Trái', body2: 'Phải', notes: '', shapes: [], anims: [], transition: newTransition('Quét'), hidden: true },
    ];
    const bytes = await writePptx({ slides, master, layouts, hf: { date: true, dateAuto: true, dateFixed: '', num: true, footer: true, footerText: 'Chân trang P.Office', notOnTitle: true }, title: 'Tệp mới' });
    const out = join(OUT, 'new.pptx');
    writeFileSync(out, bytes);
    const j = inspect(out);
    expect(j.size).toEqual([12192000, 6858000]);
    expect(j.slides).toHaveLength(3);
    expect(j.slides[0].title).toBe('BÁO CÁO'); expect(j.slides[0].notes).toBe('Ghi chú mở đầu');
    expect(j.slides[1].shapes.map((s: { text: string }) => s.text)).toContain('Hình chữ nhật');
    expect(j.slides[1].shapes.map((s: { text: string }) => s.text)).toContain('Chân trang P.Office');
    expect(j.slides[1].transition).toEqual(['transition']); expect(j.slides[1].timing).toBeGreaterThan(5);
    expect(j.slides[2].hidden).toBe(true);
    expect(j.layouts.length).toBe(layouts.length);
    expect(j.sections.map((s: [string, number]) => s[0])).toEqual(['Mở đầu']);
    expect(j.title).toBe('Tệp mới');
    const again = await readPptx(bytes);
    expect(again.slides[1].shapes.map((x) => x.kind)).toEqual(['rect', 'ellipse']);
    expect(again.slides[1].transition.type).toBe('Đẩy');
    expect(again.slides[1].anims.length).toBeGreaterThan(0);
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, out], { timeout: 120000 });
    const txt = execFileSync('pdftotext', [join(OUT, 'new.pdf'), '-']).toString();
    expect(txt).toContain('BÁO CÁO'); expect(txt).toContain('Hình chữ nhật');
  });
});
