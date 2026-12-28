#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

fn main() {
    if std::env::args().any(|a| a == "--self-check") {
        assert_eq!(report_core::VERSION, env!("CARGO_PKG_VERSION"));
        return;
    }
    tauri::Builder::default()
        .run(tauri::generate_context!())
        .expect("Unable to start ReportTools");
}
