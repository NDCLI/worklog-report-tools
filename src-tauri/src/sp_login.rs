use crate::settings;
use report_sync::{
    sharepoint::{extract_sp_site_url, Session},
    Result,
};
use std::{
    sync::{
        atomic::{AtomicU64, Ordering},
        Mutex,
    },
    time::Duration,
};
use tauri::{AppHandle, Emitter, Manager, WebviewUrl, WebviewWindowBuilder};

// Serialize the last generation check and cookie write with logout.
static SESSION_WRITE: Mutex<()> = Mutex::new(());
static GENERATION: AtomicU64 = AtomicU64::new(0);
pub fn open(app: &AppHandle, raw: &str) -> Result<()> {
    let site = extract_sp_site_url(raw)?;
    let host = site
        .host_str()
        .ok_or("Thiếu địa chỉ SharePoint")?
        .to_string();
    if let Some(window) = app.get_webview_window("sp-login") {
        window.set_focus()?;
        return Ok(());
    }
    let epoch = GENERATION.fetch_add(1, Ordering::SeqCst) + 1;
    let dir = settings::cache()?;
    let window = WebviewWindowBuilder::new(app, "sp-login", WebviewUrl::External(site.clone()))
        .title("Đăng nhập SharePoint")
        .inner_size(940., 720.)
        .data_directory(report_sync::profile::for_login(&settings::root()?)?)
        .on_navigation(|u| u.scheme() == "https" || u.as_str() == "about:blank")
        .build()?;
    let app = app.clone();
    // WebView2's cookie retrieval must not block the Windows event thread.
    std::thread::spawn(move || {
        let current = || {
            GENERATION.load(Ordering::SeqCst) == epoch
                && app.get_webview_window("sp-login").is_some()
        };
        while current() {
            std::thread::sleep(Duration::from_millis(900));
            if !current() {
                return;
            }
            let Ok(items) = window.cookies_for_url(site.clone()) else {
                continue;
            };
            let mut cookies = std::collections::BTreeMap::new();
            for c in items {
                if matches!(c.name(), "FedAuth" | "rtFa") && !c.value().is_empty() {
                    cookies.insert(c.name().into(), c.value().into());
                }
            }
            if !cookies.contains_key("FedAuth") || !cookies.contains_key("rtFa") {
                continue;
            }
            let _commit = SESSION_WRITE.lock().unwrap_or_else(|e| e.into_inner());
            if !current() {
                return;
            }
            let session = Session {
                host: host.clone(),
                cookies,
            };
            if session.store(&dir).is_ok() {
                let _ = app.emit_to("main", "sp-login-success", &host);
            } else {
                let _ = app.emit_to("main", "sp-login-error", "Không lưu được phiên SharePoint");
            }
            drop(_commit);
            let _ = window.close();
            return;
        }
    });
    Ok(())
}
pub fn logout(app: &AppHandle) -> Result<()> {
    {
        let _commit = SESSION_WRITE.lock().unwrap_or_else(|e| e.into_inner());
        GENERATION.fetch_add(1, Ordering::SeqCst);
    }
    let window = app.get_webview_window("sp-login");
    if let Some(w) = window.as_ref() {
        if w.clear_all_browsing_data().is_err() {
            eprintln!("WebView2 could not clear browsing data. Resetting the profile.");
        }
    }
    let closed = window.map(|w| w.close()).transpose();
    report_sync::profile::sign_out(&settings::root()?)?;
    closed?;
    Ok(())
}
