// Không mở cửa sổ dòng lệnh kèm theo trên Windows ở bản phát hành
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

fn main() {
  poffice_lib::run();
}
