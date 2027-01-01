# Tệp thử sửa kiểu cha và thay hàng loạt: MucA (đậm, cỡ 13) → MucB dựa trên MucA (nghiêng, không ghi cỡ chữ) → MucC dựa trên MucB (cỡ 11 riêng);
# đoạn MucA có một run bỏ đậm; đầu trang và bảng có chữ cần thay.   python3 make_style_tree.py <ra.docx>
import sys
from docx import Document
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE

d = Document(); n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(13)
def style(name, base, **f):
    s = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH); s.base_style = d.styles[base]; s.quick_style = True
    for k, v in f.items(): setattr(s.font, k, v)
style('MucA', 'Normal', bold=True, size=Pt(13)); style('MucB', 'MucA', italic=True); style('MucC', 'MucB', size=Pt(11))
p = d.add_paragraph('Mục A đậm', style='MucA'); r = p.add_run(' phần mềm thường'); r.bold = False
d.add_paragraph('Mục B phần mềm', style='MucB'); d.add_paragraph('Mục C', style='MucC')
d.add_paragraph('Nội dung phần mềm.')
d.add_table(rows=1, cols=1).cell(0, 0).text = 'Ô phần mềm'
d.sections[0].header.paragraphs[0].add_run('Đầu trang phần mềm').italic = True
d.save(sys.argv[1])
