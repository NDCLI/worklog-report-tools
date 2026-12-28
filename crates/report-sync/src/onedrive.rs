use crate::defaults::ONEDRIVE_PRIMARY_PATH;
use std::{
    env, fs,
    path::{Path, PathBuf},
};
use unicode_normalization::UnicodeNormalization;
pub fn get_onedrive_dirs() -> Vec<PathBuf> {
    let mut roots = vec![];
    let primary = Path::new(ONEDRIVE_PRIMARY_PATH);
    if let Some(p) = primary.parent() {
        roots.push(p.to_owned())
    }
    for var in ["OneDriveCommercial", "OneDrive"] {
        if let Some(p) = env::var_os(var).filter(|s| !s.is_empty()) {
            roots.push(p.into())
        }
    }
    if let Some(home) = env::var_os("USERPROFILE").or_else(|| env::var_os("HOME")) {
        roots.extend(children(Path::new(&home), "onedrive", true));
    }
    let mut dirs = vec![
        primary.to_owned(),
        PathBuf::from(ONEDRIVE_PRIMARY_PATH.nfc().collect::<String>()),
        PathBuf::from(ONEDRIVE_PRIMARY_PATH.nfd().collect::<String>()),
    ];
    for root in roots {
        dirs.extend(children(&root, "ai lab annotation", false));
        dirs.push(root)
    }
    let mut seen = std::collections::HashSet::new();
    dirs.retain(|p| seen.insert(p.clone()));
    dirs
}
fn children(root: &Path, needle: &str, prefix: bool) -> Vec<PathBuf> {
    fs::read_dir(root)
        .into_iter()
        .flatten()
        .flatten()
        .filter(|e| {
            let name = e.file_name().to_string_lossy().to_lowercase();
            if prefix {
                name.starts_with(needle)
            } else {
                name.contains(needle)
            }
        })
        .map(|e| e.path())
        .collect()
}
pub fn find_default_files(dirs: &[PathBuf]) -> [String; 3] {
    let mut out: [String; 3] = Default::default();
    for dir in dirs {
        let mut newest = [None; 3];
        for f in fs::read_dir(dir).into_iter().flatten().flatten() {
            let name = f.file_name().to_string_lossy().to_lowercase();
            if !name.ends_with(".xlsx") || name.starts_with("~$") || name.contains("copy") {
                continue;
            }
            let idx = if name.contains("work_log") && !name.contains("re_id") {
                0
            } else if name.contains("inspection") && name.contains("rework") {
                1
            } else if name.contains("distribution") {
                2
            } else {
                continue;
            };
            if !out[idx].is_empty() && newest[idx].is_none() {
                continue;
            }
            let Ok(meta) = f.metadata() else { continue };
            if !meta.is_file() {
                continue;
            }
            let stamp = meta.modified().unwrap_or(std::time::UNIX_EPOCH);
            if newest[idx].is_none_or(|t| stamp > t) {
                newest[idx] = Some(stamp);
                out[idx] = f.path().to_string_lossy().into_owned()
            }
        }
        if out.iter().all(|p| !p.is_empty()) {
            break;
        }
    }
    out
}
#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn directory_priority_and_exclusions() {
        let d = tempfile::tempdir().unwrap();
        let second = d.path().join("second");
        fs::create_dir(&second).unwrap();
        for n in [
            "~$work_log.xlsx",
            "Work_log_RE_ID.xlsx",
            "Distribution_copy.xlsx",
            "Inspection_And_Rework.xlsx",
            "Work_log_a.xlsx",
        ] {
            fs::write(d.path().join(n), []).unwrap()
        }
        fs::write(second.join("Work_log_new.xlsx"), []).unwrap();
        fs::write(second.join("distribution.xlsx"), []).unwrap();
        let paths = find_default_files(&[d.path().to_path_buf(), second]);
        assert!(paths[0].ends_with("Work_log_a.xlsx"));
        assert!(paths[1].ends_with("Inspection_And_Rework.xlsx"));
        assert!(paths[2].ends_with("distribution.xlsx"));
    }
}
