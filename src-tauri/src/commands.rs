use crate::{
    settings::{self, Settings},
    sp_login, updater,
};
use chrono::NaiveDate;
use report_core::{
    audit::Filters,
    exporter,
    models::{LoadedDataset, ReportResult},
    parser, report,
};
use report_sync::{onedrive, sharepoint, Result};
use serde::{Deserialize, Serialize};
use std::{
    path::Path,
    sync::{
        atomic::{AtomicUsize, Ordering},
        Arc, Mutex,
    },
};
use tauri::{AppHandle, Emitter, State};
type Reply<T> = std::result::Result<T, String>;
fn err(e: impl std::fmt::Display) -> String {
    e.to_string()
}
#[derive(Default)]
pub struct Store {
    data: Mutex<Option<Arc<LoadedDataset>>>,
    report: Mutex<Option<Arc<ReportResult>>>,
    sync: tokio::sync::Mutex<()>,
}
#[derive(Serialize)]
pub struct Startup {
    version: &'static str,
    update_failed: bool,
    settings: Settings,
    host: Option<String>,
    check: bool,
}
#[tauri::command]
pub fn startup() -> Reply<Startup> {
    let mut settings = Settings::read().map_err(err)?;
    let cache = settings::cache().map_err(err)?;
    let host = sharepoint::Session::load(&cache).ok().map(|s| s.host);
    let mut paths = settings.paths();
    let from_cache = sharepoint::FILES.map(|f| cache.join(f));
    let cached = from_cache.iter().take(2).all(|p| p.is_file());
    if cached
        && (settings.source_type == "sharepoint"
            || paths[..2].iter().all(|p| !Path::new(p).is_file()))
    {
        settings.set_paths(
            from_cache.map(|p| {
                if p.is_file() {
                    p.to_string_lossy().into_owned()
                } else {
                    String::new()
                }
            }),
            "sharepoint",
        )
    } else {
        for p in &mut paths {
            if !Path::new(p).is_file() {
                p.clear()
            }
        }
        let kind = settings.source_type.clone();
        settings.set_paths(paths, &kind)
    }
    Ok(Startup {
        version: updater::running_version(),
        update_failed: std::env::var_os("REPORT_UPDATE_FAILED").is_some(),
        settings,
        host,
        check: std::env::args().any(|a| a == "--sharepoint-check"),
    })
}
#[tauri::command]
pub fn save_settings(settings: Settings) -> Reply<()> {
    settings.save().map_err(err)
}
#[tauri::command]
pub async fn find_onedrive() -> Reply<[String; 3]> {
    tauri::async_runtime::spawn_blocking(|| {
        onedrive::find_default_files(&onedrive::get_onedrive_dirs())
    })
    .await
    .map_err(err)
}
#[tauri::command]
pub async fn pick_excel() -> Option<String> {
    rfd::AsyncFileDialog::new()
        .add_filter("Excel", &["xlsx"])
        .pick_file()
        .await
        .map(|f| f.path().to_string_lossy().into_owned())
}
#[derive(Serialize)]
pub struct DatasetInfo {
    annotators: std::collections::BTreeMap<String, String>,
    tasks: Vec<String>,
    inspectors: Vec<String>,
    min_date: Option<NaiveDate>,
    max_date: Option<NaiveDate>,
    warnings: Vec<String>,
}
#[tauri::command]
pub async fn load_dataset(
    app: AppHandle,
    state: State<'_, Store>,
    paths: [String; 3],
) -> Reply<DatasetInfo> {
    if paths[..2].iter().all(|s| s.is_empty()) {
        return Err("Chọn Work Log hoặc Review".into());
    }
    for path in paths.iter().filter(|p| !p.is_empty()) {
        if !path.to_lowercase().ends_with(".xlsx") || !Path::new(path).is_file() {
            return Err("Vui lòng chọn tệp .xlsx có sẵn".into());
        }
    }
    let _ = app.emit_to("main", "progress", 10);
    let ds = tauri::async_runtime::spawn_blocking(move || {
        parser::load_dataset(&paths[0], &paths[1], &paths[2], true)
    })
    .await
    .map_err(err)?
    .map_err(err)?;
    let mut inspectors: Vec<_> = report_core::normalize::FIRST_REVIEWER_KEYS
        .iter()
        .map(|k| report_core::normalize::display_annotator_name(k))
        .collect();
    inspectors.sort();
    let meta = DatasetInfo {
        annotators: ds.annotators.clone(),
        tasks: ds.tasks.clone(),
        inspectors,
        min_date: ds.min_date,
        max_date: ds.max_date,
        warnings: ds.warnings.clone(),
    };
    *state.data.lock().map_err(err)? = Some(Arc::new(ds));
    *state.report.lock().map_err(err)? = None;
    let _ = app.emit_to("main", "progress", 85);
    Ok(meta)
}
#[derive(Deserialize)]
pub struct Query {
    start: NaiveDate,
    end: NaiveDate,
    mode: String,
    people: Option<Vec<String>>,
    tasks: Option<Vec<String>>,
    inspectors: Option<Vec<String>>,
}
#[tauri::command]
pub async fn build_report(state: State<'_, Store>, query: Query) -> Reply<serde_json::Value> {
    let ds = state
        .data
        .lock()
        .map_err(err)?
        .clone()
        .ok_or("Chưa nạp dữ liệu")?;
    if query.end < query.start {
        return Err("Khoảng ngày không hợp lệ".into());
    }
    let input = ds.clone();
    let (rep, view) = tauri::async_runtime::spawn_blocking(move || {
        let filters = Filters {
            people: query.people.map(|v| v.into_iter().collect()),
            tasks: query.tasks.map(|v| v.into_iter().collect()),
        };
        let mut rep = report::build_report(&input, query.start, query.end, &filters, &query.mode);
        if let Some(names) = query.inspectors {
            rep.inspector_groups
                .retain(|g| names.contains(&g.inspector));
            rep.reviewer_audit_rows
                .retain(|g| names.contains(&g.inspector));
            rep.reviewer_daily_diffs
                .retain(|g| names.contains(&g.inspector));
        }
        let mut view = serde_json::to_value(&rep).map_err(err)?;
        for (row, original) in view["all_rows"]
            .as_array_mut()
            .into_iter()
            .flatten()
            .zip(&rep.all_rows)
        {
            row["daily_diffs"] = serde_json::json!(
                report_core::audit::worker::merge_job_id_diff_rows(&original.daily_diffs)
            );
        }
        view["ranking"] = serde_json::json!([
            report::ranking(&rep, false, false),
            report::ranking(&rep, true, false),
            report::ranking(&rep, false, true),
            report::ranking(&rep, true, true)
        ]);
        Ok::<_, String>((rep, view))
    })
    .await
    .map_err(err)??;
    let current = state.data.lock().map_err(err)?;
    if !current.as_ref().is_some_and(|v| Arc::ptr_eq(v, &ds)) {
        return Err("Nguồn đã thay đổi".into());
    }
    *state.report.lock().map_err(err)? = Some(Arc::new(rep));
    Ok(view)
}
#[tauri::command]
pub async fn export_excel(
    state: State<'_, Store>,
    selected: [bool; 5],
    highlight: bool,
) -> Reply<Option<String>> {
    let r = state
        .report
        .lock()
        .map_err(err)?
        .clone()
        .ok_or("Chưa có báo cáo")?;
    let name = format!("Report_{}_{}.xlsx", r.start_date, r.end_date);
    let Some(f) = rfd::AsyncFileDialog::new()
        .set_file_name(name)
        .add_filter("Excel", &["xlsx"])
        .save_file()
        .await
    else {
        return Ok(None);
    };
    let path = f.path().with_extension("xlsx");
    let display = path.to_string_lossy().into_owned();
    tauri::async_runtime::spawn_blocking(move || {
        exporter::export_excel(&path, &r, selected, highlight)
    })
    .await
    .map_err(err)?
    .map_err(err)?;
    Ok(Some(display))
}
#[tauri::command]
pub async fn open_sp_login(app: AppHandle, state: State<'_, Store>, url: String) -> Reply<()> {
    let _guard = state.sync.lock().await;
    tauri::async_runtime::spawn_blocking(move || sp_login::open(&app, &url))
        .await
        .map_err(err)?
        .map_err(err)
}
#[tauri::command]
pub async fn logout(app: AppHandle, state: State<'_, Store>) -> Reply<()> {
    let _guard = state.sync.lock().await;
    tauri::async_runtime::spawn_blocking(move || sp_login::logout(&app))
        .await
        .map_err(err)?
        .map_err(err)
}
#[tauri::command]
pub async fn sync_sharepoint(
    app: AppHandle,
    state: State<'_, Store>,
    urls: [String; 3],
    force_download: bool,
) -> Reply<[String; 3]> {
    let _guard = state.sync.lock().await;
    let total = urls.iter().filter(|s| !s.is_empty()).count().max(1);
    let completed = AtomicUsize::new(0);
    let _ = app.emit_to("main", "progress", 5);
    let progress = |_| {
        let percent = (completed.fetch_add(1, Ordering::Relaxed) + 1) * 100 / total;
        let _ = app.emit_to("main", "progress", percent);
    };
    let cache = settings::cache().map_err(err)?;
    sharepoint::sync(&cache, urls, force_download, progress)
        .await
        .map_err(err)
}
#[tauri::command]
pub async fn check_update() -> Reply<Option<updater::Update>> {
    updater::check().await.map_err(err)
}
#[tauri::command]
pub async fn apply_update(app: AppHandle, version: String) -> Reply<()> {
    updater::apply(&version).await.map_err(err)?;
    app.exit(0);
    Ok(())
}
pub fn self_check() -> Result<()> {
    if report_core::VERSION != env!("CARGO_PKG_VERSION")
        || report_core::normalize::parse_box_from_note("Bbox: 3 Box=4").0 != Some(7)
    {
        return Err("Invalid engine".into());
    }
    let dir = tempfile::tempdir()?;
    let file = dir.path().join("smoke.xlsx");
    exporter::export_excel(&file, &ReportResult::default(), [true; 5], true)?;
    if !std::fs::read(file)?.starts_with(b"PK") {
        return Err("Invalid workbook".into());
    }
    sharepoint::build_download_candidates(report_sync::defaults::DEFAULT_SP_WL_URL)?;
    Ok(())
}

/// Exercise the release binary's normal import/report/export pipeline without
/// touching a user's settings, cache, or existing reports.
pub fn export_check(args: Vec<String>) -> Result<()> {
    let [fixtures, output] = args.as_slice() else {
        return Err("Expected fixture directory and new .xlsx output".into());
    };
    let path = Path::new(output);
    if path.exists() || path.extension().is_none_or(|ext| ext != "xlsx") {
        return Err("Expected a new .xlsx file".into());
    }
    let [wl, rw, dist] = ["sample-wl.xlsx", "sample-rw.xlsx", "sample-dist.xlsx"].map(|name| {
        Path::new(fixtures)
            .join(name)
            .to_string_lossy()
            .into_owned()
    });
    let ds = parser::load_dataset(&wl, &rw, &dist, false)?;
    let day = NaiveDate::from_ymd_opt(2026, 12, 1).ok_or("Invalid date")?;
    let report = report::build_report(&ds, day, day, &Filters::default(), "rework");
    if !ds.warnings.is_empty()
        || report.annotator_rows.len() != 2
        || report.inspector_groups.len() != 1
    {
        return Err("Invalid fixture results".into());
    }
    exporter::export_excel(path, &report, [true; 5], true)
}
