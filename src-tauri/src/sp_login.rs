use crate::settings;
use report_sync::{
    sharepoint::{extract_sp_site_url, Session},
    Result,
};
use std::{
    fs,
    sync::atomic::{AtomicU64, Ordering},
    time::Duration,
};
use tauri::{AppHandle, Emitter, Manager, WebviewUrl, WebviewWindowBuilder};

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
        .data_directory(settings::root()?.join("sp_web_profile_v2"))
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
            let _ = window.close();
            return;
        }
    });
    Ok(())
}
pub fn logout(app: &AppHandle) -> Result<()> {
    GENERATION.fetch_add(1, Ordering::SeqCst);
    if let Some(w) = app.get_webview_window("sp-login") {
        w.clear_all_browsing_data()?;
        w.close()?;
    }
    let dir = settings::cache()?;
    for name in ["sp_cookies.json", "sp_session.txt", "sp_cache_meta.json"] {
        let p = dir.join(name);
        if p.is_file() {
            fs::remove_file(p)?
        }
    }
    let profile = settings::root()?.join("sp_web_profile_v2");
    if profile.exists() {
        for n in 0..10 {
            match fs::remove_dir_all(&profile) {
                Ok(()) => break,
                Err(_) if n < 9 => std::thread::sleep(Duration::from_millis(300)),
                Err(e) => return Err(e.into()),
            }
        }
    }
    Ok(())
}
