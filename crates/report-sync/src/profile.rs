//! Keep the saved SharePoint session separate from WebView2's lockable files.
use crate::Result;
use std::{
    fs, io,
    path::{Path, PathBuf},
    thread,
    time::Duration,
};

const PROFILE: &str = "sp_web_profile_v2";
const PENDING: &str = "sp_cache/sp_profile_reset.pending";

fn forget(path: &Path) -> io::Result<()> {
    match fs::remove_file(path) {
        Err(e) if e.kind() == io::ErrorKind::NotFound => Ok(()),
        result => result,
    }
}

fn remove_profile(path: &Path) -> io::Result<bool> {
    for attempt in 0..10 {
        match fs::remove_dir_all(path) {
            Ok(()) => return Ok(true),
            Err(e) if e.kind() == io::ErrorKind::NotFound => return Ok(true),
            // WebView2 can keep handles open briefly after the window closes.
            Err(e)
                if e.kind() == io::ErrorKind::PermissionDenied
                    || matches!(e.raw_os_error(), Some(32 | 33 | 145)) =>
            {
                if attempt == 9 {
                    return Ok(false);
                }
                thread::sleep(Duration::from_millis(300));
            }
            Err(e) => return Err(e),
        }
    }
    Ok(false)
}

pub fn sign_out(root: &Path) -> Result<()> {
    clear(root, remove_profile)
}

fn clear(root: &Path, remove: impl FnOnce(&Path) -> io::Result<bool>) -> Result<()> {
    let cache = root.join("sp_cache");
    let profile = root.join(PROFILE);
    // The marker survives an app restart. Never reconnect a logged-out user
    // to the old profile just because WebView2 kept the folder locked.
    fs::create_dir_all(&cache)?;
    let pending = root.join(PENDING);
    fs::write(&pending, b"")?;
    let cookies = forget(&cache.join("sp_cookies.json"));
    let session = forget(&cache.join("sp_session.txt"));
    let metadata = forget(&cache.join("sp_cache_meta.json"));
    cookies?;
    session?;
    metadata?;
    if remove(&profile)? {
        forget(&pending)?;
    } else {
        eprintln!("WebView2 profile still in use. Cleanup deferred.");
    }
    Ok(())
}

pub fn for_login(root: &Path) -> Result<PathBuf> {
    prepare(root, remove_profile)
}

fn prepare(root: &Path, remove: impl FnOnce(&Path) -> io::Result<bool>) -> Result<PathBuf> {
    let profile = root.join(PROFILE);
    let pending = root.join(PENDING);
    if pending.try_exists()? {
        if remove(&profile)? {
            forget(&pending)?;
        } else {
            // A new, empty data directory cannot see the old WebView cookies.
            // The pending marker covers this subfolder on the next cleanup.
            fs::create_dir_all(&profile)?;
            return Ok(tempfile::Builder::new()
                .prefix("login-")
                .tempdir_in(profile)?
                .keep());
        }
    }
    Ok(profile)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn locked_profile_survives_restart_without_reusing_cookies() {
        let tmp = tempfile::tempdir().unwrap();
        let root = tmp.path();
        let cache = root.join("sp_cache");
        let old = root.join(PROFILE);
        fs::create_dir_all(&old).unwrap();
        fs::create_dir_all(&cache).unwrap();
        fs::write(old.join("cookies"), b"fixture").unwrap();
        for name in [
            "sp_cookies.json",
            "sp_session.txt",
            "sp_cache_meta.json",
            "workbook.xlsx",
        ] {
            fs::write(cache.join(name), b"fixture").unwrap();
        }
        clear(root, |_| Ok(false)).unwrap();
        assert!(root.join(PENDING).exists());
        for name in ["sp_cookies.json", "sp_session.txt", "sp_cache_meta.json"] {
            assert!(!cache.join(name).exists());
        }
        assert!(cache.join("workbook.xlsx").exists());
        let fresh = prepare(root, |_| Ok(false)).unwrap();
        assert_ne!(fresh, old);
        assert_eq!(fresh.read_dir().unwrap().count(), 0);
        assert_ne!(prepare(root, |_| Ok(false)).unwrap(), fresh);
        assert_eq!(for_login(root).unwrap(), old);
        assert!(!old.exists());
        assert!(!root.join(PENDING).exists());
        sign_out(root).unwrap();
        sign_out(root).unwrap();
    }
    #[test]
    fn failure_to_remove_credentials_is_not_a_successful_logout() {
        let tmp = tempfile::tempdir().unwrap();
        fs::create_dir_all(tmp.path().join("sp_cache/sp_cookies.json")).unwrap();
        assert!(sign_out(tmp.path()).is_err());
    }
    #[test]
    fn current_profile_is_untouched_until_logout() {
        let tmp = tempfile::tempdir().unwrap();
        let root = tmp.path();
        let profile = root.join(PROFILE);
        fs::create_dir(&profile).unwrap();
        fs::write(profile.join("example"), b"test").unwrap();
        assert_eq!(for_login(root).unwrap(), profile);
        assert!(profile.join("example").is_file());
        sign_out(root).unwrap();
        assert!(!profile.exists());
    }
}
