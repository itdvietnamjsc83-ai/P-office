; Cài bản mới đè thẳng lên bản cũ (người dùng dặn 29/12/2026): không hỏi gỡ bản cũ, không hỏi xóa dữ liệu, giấy phép và cài đặt giữ nguyên.
;
; Bộ cài mặc định của Tauri dừng ở trang "Đã được cài đặt" và chọn sẵn "Gỡ cài đặt trước khi cài đặt"; làm theo thì trình gỡ hiện ô
; "Xóa dữ liệu ứng dụng", đánh dấu vào là mất giấy phép. Ở đây, bấm Next ở trang chào mừng mà máy đã có P.Office thì bật tạm chế độ thụ động
; và cập nhật của chính bộ cài đó: trang hỏi gỡ và trang chọn thư mục tự qua (cài vào đúng thư mục cũ), rồi trả lại chế độ thường trước khi
; chép tệp, nên vẫn hỏi đóng P.Office đang chạy và vẫn hiện trang hoàn tất.
; Bản cài bằng gói .msi, hoặc máy thiếu WebView2: giữ nguyên các bước của Tauri (phải gỡ gói .msi; phải tải WebView2).
;
; Đoạn này dựa vào tên hàm và biến của mẫu installer.nsi trong tauri-bundler 2.11 (FindWixInstall, PassiveMode, UpdateMode). Nâng cấp
; @tauri-apps/cli thì chạy lại tests/installer/run.sh.

; trang đầu tiên của bộ cài (trang chào mừng) nhận hàm này
!define MUI_PAGE_CUSTOMFUNCTION_LEAVE PoOverInstall

; đặt hàm ở đây vì macro này được chèn sau khi các biến đã khai báo
!macro NSIS_HOOK_PREFINISHPAGE
  Var PoOver

  Function PoOverInstall
    StrCpy $PoOver ""
    ReadRegStr $0 SHCTX "${UNINSTKEY}" "UninstallString"
    ${IfThen} $0 == "" ${|} Return ${|}
    Call FindWixInstall
    ${IfThen} $WixSearchResult != "" ${|} Return ${|}
    StrCpy $1 "Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    ReadRegStr $0 HKLM "SOFTWARE\WOW6432Node\$1" "pv"
    ${IfThen} $0 == "" ${|} ReadRegStr $0 HKLM "SOFTWARE\$1" "pv" ${|}
    ${IfThen} $0 == "" ${|} ReadRegStr $0 HKCU "SOFTWARE\$1" "pv" ${|}
    ${IfThen} $0 == "" ${|} Return ${|}
    ${If} $PassiveMode <> 1
      StrCpy $PoOver 1
      StrCpy $PassiveMode 1
    ${EndIf}
    StrCpy $UpdateMode 1
  FunctionEnd
!macroend

!macro NSIS_HOOK_PREINSTALL
  ${If} $PoOver = 1
    StrCpy $PassiveMode 0
  ${EndIf}
!macroend

; Biểu tượng tệp Pw, Ps, Pp (người dùng dặn 29/12/2026): Tauri gán biểu tượng của ứng dụng cho mọi loại tệp, ở đây đổi sang biểu tượng riêng.
; Tên loại tệp phải trùng "name" trong tauri.windows.conf.json. Trình gỡ của Tauri xóa cả khóa loại tệp nên không cần gỡ riêng.
!macro PoFileIcon CLASS ICO
  WriteRegStr SHCTX "Software\Classes\${CLASS}\DefaultIcon" "" "$INSTDIR\icons\${ICO}.ico,0"
!macroend
!macro NSIS_HOOK_POSTINSTALL
  !insertmacro PoFileIcon "Word Document" writer
  !insertmacro PoFileIcon "Word Document Macro-Enabled" writer
  !insertmacro PoFileIcon "Word Document 97-2003" writer
  !insertmacro PoFileIcon "Excel Workbook" sheet
  !insertmacro PoFileIcon "Excel Workbook Macro-Enabled" sheet
  !insertmacro PoFileIcon "Excel Workbook 97-2003" sheet
  !insertmacro PoFileIcon "PowerPoint Presentation" slide
  !insertmacro PoFileIcon "PowerPoint Presentation Macro-Enabled" slide
  !insertmacro PoFileIcon "PowerPoint Presentation 97-2003" slide
  ; báo Windows vẽ lại biểu tượng, không phải đăng xuất
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend
