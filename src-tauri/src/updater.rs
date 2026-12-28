use report_sync::Result;
use reqwest::Client;
use semver::Version;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::{fs, io::Write, process::Command, time::Duration};

const REPO: &str = "NDCLI/worklog-report-tools";
const MAX_BYTES: usize = 25 * 1024 * 1024;
#[derive(Serialize)]
pub struct Update {
    pub version: String,
    pub changelog: String,
    pub bytes: usize,
}
#[derive(Deserialize)]
struct Release {
    tag_name: String,
    body: Option<String>,
    assets: Vec<Asset>,
    prerelease: bool,
    draft: bool,
}
#[derive(Deserialize)]
struct Asset {
    name: String,
    size: usize,
}
fn http() -> Result<Client> {
    Ok(Client::builder()
        .https_only(true)
        .user_agent(concat!("ReportTools/", env!("CARGO_PKG_VERSION")))
        .timeout(Duration::from_secs(120))
        .build()?)
}
// A preview must compare lower than the final version with the same base.
pub fn running_version() -> &'static str {
    let base = env!("CARGO_PKG_VERSION");
    option_env!("TAG")
        .and_then(|tag| tag.strip_prefix('v'))
        .filter(|v| {
            v.strip_prefix(base)
                .is_some_and(|suffix| suffix.starts_with("-rc."))
                && Version::parse(v).is_ok()
        })
        .unwrap_or(base)
}
pub async fn check() -> Result<Option<Update>> {
    let release: Release = http()?
        .get(format!(
            "https://api.github.com/repos/{REPO}/releases/latest"
        ))
        .send()
        .await?
        .error_for_status()?
        .json()
        .await?;
    let v = release.tag_name.trim_start_matches('v');
    let current = Version::parse(running_version())?;
    let Ok(version) = Version::parse(v) else {
        return Ok(None);
    };
    if version <= current || !version.pre.is_empty() || release.prerelease || release.draft {
        return Ok(None);
    }
    let exe = release
        .assets
        .iter()
        .find(|a| a.name == "ReportTools.exe")
        .ok_or("Thiếu ReportTools.exe")?;
    if !release
        .assets
        .iter()
        .any(|a| a.name == "ReportTools.exe.sha256" && a.size < 1024)
        || exe.size >= MAX_BYTES
    {
        return Err("Gói cập nhật không hợp lệ".into());
    }
    Ok(Some(Update {
        version: version.to_string(),
        changelog: release.body.unwrap_or_default(),
        bytes: exe.size,
    }))
}
fn verify(data: &[u8], hash: &str) -> Result<()> {
    if !data.starts_with(b"MZ") || data.len() < 64 || data.len() >= MAX_BYTES {
        return Err("Tệp PE không hợp lệ".into());
    }
    let offset = u32::from_le_bytes(data[60..64].try_into()?) as usize;
    if data.get(offset..offset.saturating_add(4)) != Some(b"PE\0\0") {
        return Err("Chữ ký PE không hợp lệ".into());
    }
    let expected = hash.split_whitespace().next().ok_or("Thiếu SHA256")?;
    if !format!("{:x}", Sha256::digest(data)).eq_ignore_ascii_case(expected) {
        return Err("SHA256 không khớp".into());
    }
    Ok(())
}
pub async fn apply(version: &str) -> Result<()> {
    let latest = check()
        .await?
        .filter(|v| v.version == version)
        .ok_or("Phiên bản đã thay đổi, hãy kiểm tra lại")?;
    let url = format!(
        "https://github.com/{REPO}/releases/download/v{}/ReportTools.exe",
        latest.version
    );
    let client = http()?;
    let hash = client
        .get(format!("{url}.sha256"))
        .send()
        .await?
        .error_for_status()?
        .text()
        .await?;
    let mut response = client.get(url).send().await?.error_for_status()?;
    let mut data = Vec::with_capacity(latest.bytes);
    while let Some(chunk) = response.chunk().await? {
        if data.len() + chunk.len() > latest.bytes {
            return Err("Kích thước tải xuống không đúng".into());
        }
        data.extend_from_slice(&chunk);
    }
    if data.len() != latest.bytes {
        return Err("Chưa tải đủ dữ liệu".into());
    }
    verify(&data, &hash)?;
    let exe = std::env::current_exe()?;
    let mut tmp = tempfile::Builder::new()
        .prefix(".ReportTools-")
        .suffix(".tmp.exe")
        .tempfile_in(exe.parent().ok_or("Thiếu thư mục ứng dụng")?)?;
    tmp.write_all(&data)?;
    tmp.as_file().sync_all()?;
    let (file, path) = tmp.keep()?;
    drop(file);
    let mut ps = Command::new("powershell.exe");
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        ps.creation_flags(0x08000000);
    }
    let result = ps
        .env_remove("REPORT_UPDATE_FAILED")
        .env("REPORT_PID", std::process::id().to_string())
        .env("REPORT_EXE", exe)
        .env("REPORT_TMP", &path)
        .env("REPORT_SHA", format!("{:x}", Sha256::digest(&data)))
        .args([
            "-NoProfile",
            "-NonInteractive",
            "-WindowStyle",
            "Hidden",
            "-Command",
            include_str!("replace.ps1"),
        ])
        .spawn();
    if let Err(e) = result {
        let _ = fs::remove_file(path);
        return Err(e.into());
    }
    Ok(())
}
