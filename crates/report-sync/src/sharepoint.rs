use crate::Result;
use futures_util::future::try_join_all;
use percent_encoding::percent_decode_str;
use reqwest::{
    header::{self, HeaderValue},
    Client, Response, StatusCode,
};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::{
    collections::BTreeMap,
    fs,
    io::{Read, Write},
    path::{Path, PathBuf},
    time::Duration,
};
use tempfile::NamedTempFile;
use tokio::io::AsyncWriteExt;
use url::Url;

pub const FILES: [&str; 3] = [
    "Work_log_SharePoint.xlsx",
    "Inspection_And_Rework_SharePoint.xlsx",
    "Distribution_Sheet_SharePoint.xlsx",
];
const MIN_RANGE: u64 = 1_500_000;
const MAX_SIZE: u64 = 512 * 1024 * 1024;
const LOGIN: &str = "Cần đăng nhập lại SharePoint.";
#[derive(Serialize, Deserialize)]
pub struct Session {
    pub host: String,
    pub cookies: BTreeMap<String, String>,
}
impl Session {
    pub fn load(dir: &Path) -> Result<Self> {
        let raw = fs::read(dir.join("sp_cookies.json")).map_err(|_| LOGIN)?;
        let s: Self = serde_json::from_slice(&raw).map_err(|_| LOGIN)?;
        s.header()?;
        Ok(s)
    }
    pub fn store(&self, dir: &Path) -> Result<()> {
        self.header()?;
        write_json(&dir.join("sp_cookies.json"), self)
    }
    fn header(&self) -> Result<HeaderValue> {
        let value = |key: &str| {
            self.cookies
                .get(key)
                .filter(|v| !v.is_empty() && !v.contains(';'))
                .ok_or(LOGIN)
        };
        let mut h = HeaderValue::from_str(&format!(
            "FedAuth={}; rtFa={}",
            value("FedAuth")?,
            value("rtFa")?
        ))?;
        h.set_sensitive(true);
        Ok(h)
    }
}
pub fn write_json<T: Serialize>(path: &Path, v: &T) -> Result<()> {
    let parent = path.parent().ok_or("Missing parent directory")?;
    fs::create_dir_all(parent)?;
    let mut tmp = NamedTempFile::new_in(parent)?;
    serde_json::to_writer_pretty(&mut tmp, v)?;
    tmp.flush()?;
    replace(tmp, path)
}
fn replace(mut tmp: NamedTempFile, path: &Path) -> Result<()> {
    for attempt in 1..=10 {
        match tmp.persist(path) {
            Ok(_) => return Ok(()),
            Err(e)
                if attempt < 10
                    && (e.error.kind() == std::io::ErrorKind::PermissionDenied
                        || matches!(e.error.raw_os_error(), Some(32 | 33))) =>
            {
                tmp = e.file;
                std::thread::sleep(Duration::from_millis(80 * attempt))
            }
            Err(e) => return Err(e.error.into()),
        }
    }
    Err("Không thể thay thế tệp đang bị khóa".into())
}
pub fn valid_link(raw: &str) -> Result<Url> {
    let u = Url::parse(raw.trim())?;
    let tenant = u
        .host_str()
        .is_some_and(|s| s.ends_with(".sharepoint.com") && s.split('.').count() == 3);
    if u.scheme() != "https"
        || !tenant
        || !u.username().is_empty()
        || u.password().is_some()
        || u.port().is_some()
    {
        return Err("Liên kết SharePoint không hợp lệ".into());
    }
    Ok(u)
}
fn relative(u: &Url) -> String {
    let decoded = percent_decode_str(u.path()).decode_utf8_lossy();
    decoded
        .to_ascii_lowercase()
        .find("/sites/")
        .map(|i| decoded[i..].to_owned())
        .unwrap_or_default()
}
pub fn extract_sp_site_url(raw: &str) -> Result<Url> {
    let mut u = valid_link(raw)?;
    let path = relative(&u);
    let site = path
        .split('/')
        .nth(2)
        .filter(|s| !s.is_empty())
        .map(|s| format!("/sites/{s}"))
        .unwrap_or_else(|| "/".into());
    u.set_query(None);
    u.set_fragment(None);
    u.set_path(&site);
    Ok(u)
}
pub fn build_download_candidates(raw: &str) -> Result<Vec<Url>> {
    let mut url = valid_link(raw)?;
    let site = extract_sp_site_url(raw)?;
    let rel = relative(&url);
    let param = |key: &str| {
        url.query_pairs()
            .find(|(k, _)| k.eq_ignore_ascii_case(key))
            .map(|(_, v)| v.into_owned())
            .unwrap_or_default()
    };
    let mut id = param("sourcedoc");
    if id.is_empty() {
        id = param("UniqueId")
    }
    let id = id.trim().trim_matches(['{', '}']);
    let filename = param("file");
    let mut out = vec![];
    if site.path() != "/" {
        let base = site.as_str().trim_end_matches('/');
        let download = |k: &str, v: &str| -> Result<Url> {
            let mut u = Url::parse(&format!("{base}/_layouts/15/download.aspx"))?;
            u.query_pairs_mut().append_pair(k, v);
            Ok(u)
        };
        if !id.is_empty() && id.bytes().all(|b| b.is_ascii_hexdigit() || b == b'-') {
            out.push(Url::parse(&format!(
                "{base}/_api/web/GetFileById('{id}')/$value"
            ))?);
            out.push(download("UniqueId", id)?)
        }
        let direct = !rel.to_ascii_lowercase().contains("_layouts/");
        if direct || !filename.is_empty() {
            let path = if direct {
                rel.clone()
            } else {
                format!(
                    "{}/Shared Documents/{filename}",
                    percent_decode_str(site.path()).decode_utf8_lossy()
                )
            };
            let escaped = path
                .replace('%', "%25")
                .replace('\'', "''")
                .replace('#', "%23")
                .replace('?', "%3F");
            out.push(Url::parse(&format!(
                "{base}/_api/web/GetFileByServerRelativeUrl('{escaped}')/$value"
            ))?);
            if direct {
                out.push(download("SourceUrl", &rel)?)
            }
        }
    }
    let pairs: Vec<_> = url
        .query_pairs()
        .filter(|(k, _)| !matches!(k.as_ref(), "web" | "download"))
        .map(|(k, v)| (k.into_owned(), v.into_owned()))
        .collect();
    url.set_fragment(None);
    url.query_pairs_mut()
        .clear()
        .extend_pairs(pairs)
        .append_pair("download", "1");
    out.push(url);
    Ok(out)
}
#[derive(Default, Clone, Serialize, Deserialize)]
#[serde(default)]
struct Meta {
    url: String,
    etag: String,
    length: u64,
    last_modified: String,
}
fn value(resp: &Response, key: header::HeaderName) -> String {
    resp.headers()
        .get(key)
        .and_then(|h| h.to_str().ok())
        .unwrap_or_default()
        .to_string()
}
fn client(s: &Session) -> Result<Client> {
    let mut headers = header::HeaderMap::new();
    headers.insert(header::COOKIE, s.header()?);
    Ok(Client::builder()
        .user_agent(concat!("ReportTools/", env!("CARGO_PKG_VERSION")))
        .default_headers(headers)
        .redirect(reqwest::redirect::Policy::custom(|attempt| {
            let ok = attempt
                .previous()
                .first()
                .is_some_and(|first| first.origin() == attempt.url().origin());
            if ok && attempt.previous().len() < 5 {
                attempt.follow()
            } else {
                attempt.stop()
            }
        }))
        .connect_timeout(Duration::from_secs(15))
        .timeout(Duration::from_secs(120))
        .build()?)
}
async fn metadata(http: &Client, urls: &[Url]) -> Meta {
    for url in urls.iter().filter(|u| u.path().ends_with("/$value")) {
        let Some(base) = url.as_str().strip_suffix("/$value") else {
            continue;
        };
        let Ok(resp) = http
            .get(format!("{base}?$select=ETag,Length,TimeLastModified"))
            .header(header::ACCEPT, "application/json;odata=nometadata")
            .send()
            .await
        else {
            continue;
        };
        if resp.status() != StatusCode::OK {
            continue;
        }
        if let Ok(v) = resp.json::<Value>().await {
            let data = v.get("d").unwrap_or(&v);
            let etag = data["ETag"].as_str().unwrap_or_default().to_owned();
            let length = data["Length"]
                .as_u64()
                .or_else(|| data["Length"].as_str()?.parse().ok())
                .unwrap_or_default();
            if !etag.is_empty() && length > 0 {
                return Meta {
                    etag,
                    length,
                    last_modified: data["TimeLastModified"].as_str().unwrap_or_default().into(),
                    ..Default::default()
                };
            }
        }
    }
    for url in urls.iter().filter(|u| u.path().ends_with("/download.aspx")) {
        let Ok(resp) = http.head(url.clone()).send().await else {
            continue;
        };
        let etag = value(&resp, header::ETAG);
        let length = value(&resp, header::CONTENT_LENGTH).parse().unwrap_or(0);
        if resp.status() == StatusCode::OK && !etag.is_empty() && length > 0 {
            return Meta {
                etag,
                length,
                last_modified: value(&resp, header::LAST_MODIFIED),
                ..Default::default()
            };
        }
    }
    Meta::default()
}
fn valid_file(path: &Path, expected: u64) -> bool {
    let Ok(mut f) = fs::File::open(path) else {
        return false;
    };
    let mut bytes = [0; 2];
    expected > 0
        && f.metadata().is_ok_and(|m| m.len() == expected)
        && f.read_exact(&mut bytes).is_ok()
        && bytes == *b"PK"
}
async fn ranges(http: &Client, url: &Url, meta: &Meta, file: &mut tokio::fs::File) -> Result<()> {
    let len = meta.length;
    let size = len.div_ceil(6);
    let chunks = try_join_all((0..6).map(|i| async move {
        let start = size * i;
        let end = (start + size).min(len) - 1;
        let mut resp = http
            .get(url.clone())
            .header(header::RANGE, format!("bytes={start}-{end}"))
            .header(header::IF_RANGE, &meta.etag)
            .send()
            .await?;
        let tag = value(&resp, header::ETAG);
        if resp.status() != StatusCode::PARTIAL_CONTENT
            || value(&resp, header::CONTENT_RANGE) != format!("bytes {start}-{end}/{len}")
            || (!tag.is_empty() && tag != meta.etag)
        {
            return Err::<Vec<u8>, Box<dyn std::error::Error + Send + Sync>>(
                "Unsupported partial response".into(),
            );
        }
        let mut data = Vec::new();
        while let Some(block) = resp.chunk().await? {
            if data.len() + block.len() > (end - start + 1) as usize {
                return Err("Oversized response".into());
            }
            data.extend_from_slice(&block);
        }
        if data.len() != (end - start + 1) as usize {
            return Err("Incomplete range".into());
        }
        Ok(data)
    }))
    .await?;
    for chunk in chunks {
        file.write_all(&chunk).await?
    }
    Ok(())
}
async fn stream(http: &Client, url: &Url, meta: &Meta, file: &mut tokio::fs::File) -> Result<u64> {
    let mut resp = http.get(url.clone()).send().await?;
    if resp.status() != StatusCode::OK
        || value(&resp, header::CONTENT_TYPE).starts_with("text/html")
    {
        return Err(LOGIN.into());
    }
    let tag = value(&resp, header::ETAG);
    if !tag.is_empty() && !meta.etag.is_empty() && tag != meta.etag {
        return Err("ETag đã thay đổi".into());
    }
    let mut n = 0;
    while let Some(bytes) = resp.chunk().await? {
        n += bytes.len() as u64;
        if n > MAX_SIZE || (meta.length != 0 && n > meta.length) {
            return Err("Kích thước tệp không hợp lệ".into());
        }
        file.write_all(&bytes).await?;
    }
    if meta.length > 0 && n != meta.length {
        return Err("Tệp chưa tải đủ".into());
    }
    Ok(n)
}
async fn download(
    http: &Client,
    urls: &[Url],
    dest: &Path,
    prev: Option<&Meta>,
    raw: &str,
    force: bool,
) -> Result<Option<Meta>> {
    let mut meta = metadata(http, urls).await;
    meta.url = raw.into();
    if !force
        && !meta.etag.is_empty()
        && prev.is_some_and(|p| p.url == raw && p.etag == meta.etag && p.length == meta.length)
        && valid_file(dest, meta.length)
    {
        return Ok(None);
    }
    if meta.length > MAX_SIZE {
        return Err("Workbook quá lớn".into());
    }
    let parent = dest.parent().ok_or("Invalid cache path")?;
    for u in urls {
        for partial in [true, false] {
            if partial && meta.length < MIN_RANGE {
                continue;
            }
            let tmp = NamedTempFile::new_in(parent)?;
            let mut file = tokio::fs::File::from_std(tmp.reopen()?);
            let length = if partial {
                if ranges(http, u, &meta, &mut file).await.is_err() {
                    continue;
                }
                meta.length
            } else {
                let Ok(n) = stream(http, u, &meta, &mut file).await else {
                    continue;
                };
                n
            };
            file.flush().await?;
            drop(file);
            if !valid_file(tmp.path(), length) {
                continue;
            }
            let path = dest.to_owned();
            tokio::task::spawn_blocking(move || replace(tmp, &path)).await??;
            meta.length = length;
            return Ok(Some(meta));
        }
    }
    Err("Không tải được workbook. Kiểm tra đường dẫn và đăng nhập SharePoint.".into())
}
pub async fn sync(
    dir: &Path,
    urls: [String; 3],
    force: bool,
    progress: impl Fn(usize) + Send + Sync,
) -> Result<[String; 3]> {
    let session = Session::load(dir)?;
    let http = client(&session)?;
    let path = dir.join("sp_cache_meta.json");
    let mut saved: BTreeMap<String, Meta> = fs::read(&path)
        .ok()
        .and_then(|v| serde_json::from_slice(&v).ok())
        .unwrap_or_default();
    let mut paths: [String; 3] = Default::default();
    let mut requests = vec![];
    for (i, raw) in urls
        .iter()
        .enumerate()
        .filter(|(_, s)| !s.trim().is_empty())
    {
        let links = build_download_candidates(raw)?;
        if links
            .iter()
            .any(|u| u.host_str() != Some(session.host.as_str()))
        {
            return Err(LOGIN.into());
        }
        let dest: PathBuf = dir.join(FILES[i]);
        paths[i] = dest.to_string_lossy().into_owned();
        let prev = saved.get(FILES[i]).cloned();
        let (http, progress) = (&http, &progress);
        requests.push(async move {
            let changed = download(http, &links, &dest, prev.as_ref(), raw, force).await?;
            progress(i);
            Ok::<_, Box<dyn std::error::Error + Send + Sync>>((i, changed))
        });
    }
    if requests.is_empty() {
        return Err("Chưa nhập liên kết SharePoint".into());
    }
    for (i, new) in try_join_all(requests).await? {
        if let Some(m) = new {
            saved.insert(FILES[i].to_owned(), m);
        }
    }
    write_json(&path, &saved)?;
    Ok(paths)
}
#[cfg(test)]
mod tests;
