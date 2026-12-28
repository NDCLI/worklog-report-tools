#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
mod commands;
mod settings;
mod sp_login;
mod updater;
use commands::*;
fn main() {
    if std::env::args().any(|a| a == "--self-check") {
        if let Err(e) = self_check() {
            eprintln!("{e}");
            std::process::exit(1)
        }
        return;
    }
    tauri::Builder::default()
        .manage(Store::default())
        .invoke_handler(tauri::generate_handler![
            startup,
            save_settings,
            find_onedrive,
            pick_excel,
            load_dataset,
            build_report,
            export_excel,
            open_sp_login,
            logout,
            sync_sharepoint,
            check_update,
            apply_update
        ])
        .run(tauri::generate_context!())
        .expect("Unable to start ReportTools");
}
