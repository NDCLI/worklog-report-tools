use report_sync::{defaults::*, sharepoint, Result};
use serde::{Deserialize, Serialize};
use std::{collections::BTreeMap, fs, path::PathBuf};

pub fn root() -> Result<PathBuf> {
    let dir = PathBuf::from(std::env::var_os("APPDATA").ok_or("Không tìm thấy APPDATA")?)
        .join("WorklogReportPro");
    fs::create_dir_all(&dir)?;
    Ok(dir)
}
pub fn cache() -> Result<PathBuf> {
    Ok(root()?.join("sp_cache"))
}
fn path() -> Result<PathBuf> {
    Ok(root()?.join("worklog_report_settings.json"))
}
#[derive(Default, Serialize, Deserialize, Clone)]
#[serde(default)]
pub struct Settings {
    pub worklog_path: String,
    pub rework_path: String,
    pub dist_path: String,
    pub source_type: String,
    pub source_mode: String,
    pub theme: String,
    pub sp_wl_url: String,
    pub sp_rw_url: String,
    pub sp_dist_url: String,
    #[serde(flatten)]
    pub other: BTreeMap<String, serde_json::Value>,
}
impl Settings {
    pub fn read() -> Result<Self> {
        let p = path()?;
        let mut v: Self = if p.is_file() {
            let text = fs::read_to_string(p)?;
            serde_json::from_str(text.trim_start_matches('\u{feff}'))?
        } else {
            Self::default()
        };
        if v.sp_wl_url.is_empty() {
            v.sp_wl_url = DEFAULT_SP_WL_URL.into()
        }
        if v.sp_rw_url.is_empty() {
            v.sp_rw_url = DEFAULT_SP_RW_URL.into()
        }
        if v.sp_dist_url.is_empty() {
            v.sp_dist_url = DEFAULT_SP_DIST_URL.into()
        }
        if v.theme.is_empty() {
            v.theme = "light".into()
        }
        if v.source_mode.is_empty() {
            v.source_mode = "rework".into()
        }
        Ok(v)
    }
    pub fn save(&self) -> Result<()> {
        sharepoint::write_json(&path()?, self)
    }
    pub fn paths(&self) -> [String; 3] {
        [
            self.worklog_path.clone(),
            self.rework_path.clone(),
            self.dist_path.clone(),
        ]
    }
    pub fn set_paths(&mut self, paths: [String; 3], kind: &str) {
        [self.worklog_path, self.rework_path, self.dist_path] = paths;
        self.source_type = kind.into();
    }
}
