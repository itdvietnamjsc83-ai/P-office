"""Tài liệu có một bảng dài hơn 100 trang (tự dựng, không có dữ liệu của ai): 5 cột, hàng tiêu đề lặp, ô chữ nhiều dòng."""
import sys, random
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
out, rows = sys.argv[1], int(sys.argv[2]) if len(sys.argv) > 2 else 1500
random.seed(7); W = 'thiết bị máy chủ lưu trữ phần mềm quản lý văn bản cài đặt hướng dẫn sử dụng bảo hành tại nơi làm việc kiểm tra nghiệm thu bàn giao hồ sơ kỹ thuật vận hành hệ thống mạng nội bộ'.split()
txt = lambda n: ' '.join(random.choice(W) for _ in range(n)).capitalize()
d = Document(); s = d.styles['Normal']; s.font.name = 'Times New Roman'; s.font.size = Pt(13)
d.add_paragraph('Mở đầu'); [d.add_paragraph(txt(40)) for _ in range(3)]
t = d.add_table(rows=rows + 1, cols=5); t.style = 'Table Grid'; w = [Cm(1.2), Cm(3.6), Cm(6), Cm(2.6), Cm(2.6)]
trs = t._tbl.tr_lst
for r, tr in enumerate(trs):
    v = ['TT', 'Hạng mục', 'Yêu cầu kỹ thuật', 'Số lượng', 'Ghi chú'] if r == 0 else [str(r), txt(random.randint(2, 6)), txt(random.randint(6, 26)), str(random.randint(1, 900)), txt(random.randint(0, 5)) if r % 3 else '']
    for tc, x, cw in zip(tr.tc_lst, v, w):
        p = tc.p_lst[0]; tcW = tc.get_or_add_tcPr().get_or_add_tcW(); tcW.type = 'dxa'; tcW.w = cw
        if x: run = p.add_r(); run.add_t(x)
        if r == 0: b = OxmlElement('w:b'); run.get_or_add_rPr().append(b)
h = OxmlElement('w:tblHeader'); trs[0].get_or_add_trPr().append(h)
[d.add_paragraph(txt(40)) for _ in range(20)]
d.save(out)
