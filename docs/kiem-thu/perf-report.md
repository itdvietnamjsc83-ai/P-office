# Hiệu năng (Đợt 5) – máy kiểm thử 4 nhân, không GPU, Chromium headless

| Phép đo | ms | Mục tiêu Mục 9 | Ngưỡng kiểm thử |
|---|---:|---|---:|
| Mở sample1.docx | 349 | ≤ 2000 | 3000 |
| Mở sample1.xlsx | 228 | ≤ 2000 | 3000 |
| Mở sample1.pptx | 114 | ≤ 2000 | 3000 |
| Mở văn bản 100 trang (hiện trang đầu) | 150 | mở được | 15000 |
| Chia trang xong văn bản 100 trang | 600 | không khóa giao diện | 60000 |
| Mở bảng 100.000 ô | 261 | mở được | 15000 |
| Cuộn tới hàng 1000 (100.000 ô) | 204 | tức thì | 3000 |
| Sửa ô có 10 công thức phụ thuộc (100.000 ô) | 819 | không trễ | 3000 |
| Lưu bảng 100.000 ô | 2695 | không khóa giao diện | 20000 |
| Mở bài 100 trang chiếu | 228 | mở được | 15000 |
| Chuyển tới trang chiếu 100 | 41 | tức thì | 2000 |
| Chuyển tab Ribbon – Writer (trung vị) | 33 | ≤ 100 | 100 |
| Chuyển tab Ribbon – Sheet (trung vị) | 33 | ≤ 100 | 100 |
| Chuyển tab Ribbon – Slide (trung vị) | 33 | ≤ 100 | 100 |
| Chuyển tab Ribbon – Sheet sau khi lưu | 34 | ≤ 100 | 100 |
| Gõ phím cuối văn bản 100 trang (trung vị, gồm chia trang lại) | 149 | không trễ nhận thấy (≤ 100) | 150 |
| Gõ phím cuối văn bản 100 trang (tối đa) | 235 |  | 400 |

Văn bản 100 trang chia được 126 trang; bài trình chiếu 100 trang; tệp lưu 617047 byte.