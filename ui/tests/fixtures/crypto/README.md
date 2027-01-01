# Tệp mẫu có mật khẩu (Mục 7.11)

| Tệp | Mật khẩu | Kiểu mã hóa | Nguồn |
|---|---|---|---|
| sample1-matkhau.docx / .xlsx / .pptx | `Mở@2026` | Agile (msoffcrypto-tool) | sample1.* của dự án |
| 60320-protected.xlsx | `Test001!!` | Agile SHA-512 | Apache POI test-data |
| protected_sha512.xlsx | `this is a test` | Agile SHA-512 | Apache POI test-data |
| bug53475-password-is-solrcell.docx | `solrcell` (mở và sửa) | Standard (Office 2007) + w:writeProtection | Apache POI test-data |
| protected_passtika.xlsx | `tika` | Standard | Apache POI test-data |
| protect.xlsx | `VelvetSweatshop` (mặc định của Excel) | Standard | Apache POI test-data |
| password.xls | `password` | RC4 CryptoAPI | Apache POI test-data |
| 35897-type4.xls | `freedom` | RC4 | Apache POI test-data |
| password_password_cryptoapi.doc | `password` | RC4 CryptoAPI | Apache POI test-data |
| password_tika_binaryrc4.doc | `tika` | RC4 | Apache POI test-data |
| Password_Protected-hello.ppt, Password_Protected-np-hello.ppt | `hello` | RC4 CryptoAPI | Apache POI test-data |

Tệp của Apache POI (https://github.com/apache/poi/tree/trunk/test-data) theo giấy phép Apache 2.0, chỉ dùng để kiểm thử, không đóng gói vào phần mềm.
