#!/bin/bash
# Thử bộ cài Windows bằng wine: cài bản mới đè bản cũ không hỏi gỡ, giữ giấy phép (windows/installer-hooks.nsh).
#   bash run.sh <tệp x64-setup.exe của bản đã phát hành>
# Cần: makensis, wine (32 và 64 bit), Xvfb, openbox, xdotool, 7z, node, curl.
set -e
OLD=$(realpath "$1"); D=$(cd "$(dirname "$0")" && pwd); W=$(mktemp -d); cd "$W"
CLI=$(node -p "require('$D/../../../package-lock.json').packages['node_modules/@tauri-apps/cli'].version")
get() { curl -sfL "https://static.crates.io/crates/$1/$1-$2.crate" -o "$1.tgz"; mkdir "$1"; tar xzf "$1.tgz" -C "$1" --strip 1; }
get tauri-cli "$CLI"; get tauri-bundler "$(grep -A1 'name = "tauri-bundler"' tauri-cli/Cargo.lock | tail -1 | cut -d'"' -f2)"
7z x -y -oold "$OLD" >/dev/null; mkdir plug; cp 'old/$PLUGINSDIR/nsis_tauri_utils.dll' plug/; npm i --silent handlebars >/dev/null
node "$D/render.cjs" tauri-bundler/src/bundle/windows/nsis old/poffice.exe plug 99.0.0 new; (cd new; makensis -V1 -INPUTCHARSET UTF8 installer.nsi)
export WINEPREFIX="$W/wp" WINEDEBUG=-all WINEDLLOVERRIDES='mscoree,mshtml=' DISPLAY=:78; mkdir -p -m 700 "/run/user/$(id -u)" 2>/dev/null || true
Xvfb :78 -screen 0 1024x768x24 >/dev/null 2>&1 & X=$!; sleep 1; openbox >/dev/null 2>&1 &
trap 'wineserver -k || true; kill $X || true' EXIT
wine wineboot -i >/dev/null 2>&1
wine reg add 'HKCU\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}' /v pv /d 130.0.0.0 /f >/dev/null
A="$WINEPREFIX/drive_c/users/$(id -un)/AppData"; L="$A/Roaming/vn.poffice.desktop/license.json"
ver() { wine reg query 'HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\P.Office' /v DisplayVersion 2>/dev/null | tr -d '\r' | grep -o '[0-9][0-9.]*$' || true; }
# bấm Next một lần ở trang chào mừng, rồi xem bản nào đang cài
once() { wine "$1" >/dev/null 2>&1 & sleep 5; xdotool key alt+n; sleep 5; V=$(ver); wineserver -k; sleep 1; }
ok() { if [ "$2" = "$3" ]; then echo "  đạt: $1"; else echo "  HỎNG: $1 (có '$2', cần '$3')"; exit 1; fi; }
once new/setup.exe; ok 'máy chưa có P.Office: vẫn hỏi thư mục cài' "$V" ''
wine "$OLD" /S; O=$(ver); [ -n "$O" ]; mkdir -p "$(dirname "$L")"; echo giay-phep > "$L"
once new/setup.exe; ok "cài đè lên $O: bấm Next một lần là xong" "$V" 99.0.0; ok 'giấy phép còn nguyên' "$(cat "$L")" giay-phep
ico() { wine reg query "HKCU\\Software\\Classes\\$1\\DefaultIcon" /ve 2>/dev/null | tr -d '\r' | grep -o 'icons.*' || true; }
ok 'tệp Word, Excel, PowerPoint mang biểu tượng Pw, Ps, Pp' "$(ico 'Word Document') $(ico 'Excel Workbook 97-2003') $(ico 'PowerPoint Presentation Macro-Enabled')" 'icons\writer.ico,0 icons\sheet.ico,0 icons\slide.ico,0'
for i in writer sheet slide; do cmp "$D/../../icons/files/$i.ico" "$A/Local/P.Office/icons/$i.ico"; done
rm "$A/Local/P.Office/poffice.exe"; once new/setup.exe; ok 'cài lại đúng bản đang có: không hỏi, chép lại tệp' "$(ls "$A/Local/P.Office" | tr '\n' ' ')$V" 'icons poffice.exe uninstall.exe 99.0.0'
wine new/setup.exe /S; ok 'cài im lặng' "$(ver)$(cat "$L")" 99.0.0giay-phep
wine "$A/Local/P.Office/uninstall.exe" /S; sleep 5; ok 'gỡ ra: không sót biểu tượng' "$(ls "$A/Local/P.Office" 2>/dev/null)$(ico 'Word Document')" ''
