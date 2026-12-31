"""Trang chiếu có hai bảng (tự dựng) để thử chọn vùng ô: bảng kiểu mặc định của PowerPoint và bảng tự trình bày (tô, viền, ô gộp, chữ nhiều định dạng)."""
import sys
from pptx import Presentation
from pptx.util import Pt, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
P = Presentation(); P.slide_width = Cm(33.867); P.slide_height = Cm(19.05)
for own in (0, 1):
    s = P.slides.add_slide(P.slide_layouts[6]); t = s.shapes.add_table(4, 4, Cm(2), Cm(3), Cm(28), Cm(10)).table
    for r in range(4):
        for c in range(4):
            k = t.cell(r, c); k.text = f'Ô {r + 1}{c + 1}'; x = k.text_frame.paragraphs[0]
            if own:
                k.fill.solid(); k.fill.fore_color.rgb = RGBColor(0xE2, 0xEF + r, 0xDA); x.alignment = [PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.LEFT][c]
                f = x.runs[0].font; f.size = Pt(14 + 2 * c); f.name = 'Arial'; f.bold = c == 1; f.color.rgb = RGBColor(0, 0, 0)
                if c == 3: y = x.add_run(); y.text = ' đỏ'; y.font.size = Pt(14); y.font.color.rgb = RGBColor(0xC0, 0, 0); y.font.italic = True
    if own: t.cell(2, 0).merge(t.cell(2, 1))
P.save(sys.argv[1])
