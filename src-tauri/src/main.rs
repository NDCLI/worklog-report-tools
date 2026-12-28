#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
mod commands;
mod settings;
mod sp_login;
mod updater;
use commands::*;
fn main() {
    let mut args = std::env::args().skip(1);
    if let Some(mode) = args
        .next()
        .filter(|s| s == "--self-check" || s == "--export-check")
    {
        let result = if mode == "--self-check" {
            self_check()
        } else {
            export_check(args.collect())
        };
        if let Err(e) = result {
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
