use crate::{models::LoadedDataset, Result};
use std::{
    fs,
    io::{Read, Write},
    path::{Path, PathBuf},
};
pub fn path(paths: [&str; 3]) -> Option<PathBuf> {
    let root = PathBuf::from(std::env::var_os("APPDATA")?).join("WorklogReportPro/parsed_cache_rs");
    let mut hash = blake3::Hasher::new();
    hash.update(b"dataset-v1");
    for p in paths {
        hash.update(&(p.len() as u64).to_le_bytes());
        hash.update(p.as_bytes());
        if !p.is_empty() {
            let m = fs::metadata(p).ok()?;
            hash.update(&m.len().to_le_bytes());
            hash.update(
                &m.modified()
                    .ok()?
                    .duration_since(std::time::UNIX_EPOCH)
                    .ok()?
                    .as_nanos()
                    .to_le_bytes(),
            );
        }
    }
    Some(root.join(format!("{}.zst", hash.finalize().to_hex())))
}
pub fn read(path: &Path) -> Option<LoadedDataset> {
    let mut bytes = vec![];
    zstd::Decoder::new(fs::File::open(path).ok()?)
        .ok()?
        .take(256 * 1024 * 1024)
        .read_to_end(&mut bytes)
        .ok()?;
    postcard::from_bytes(&bytes).ok()
}
pub fn write(path: &Path, ds: &LoadedDataset) -> Result<()> {
    let dir = path.parent().ok_or("No cache directory")?;
    fs::create_dir_all(dir)?;
    let mut tmp = tempfile::NamedTempFile::new_in(dir)?;
    tmp.write_all(&zstd::encode_all(postcard::to_allocvec(ds)?.as_slice(), 3)?)?;
    tmp.persist(path)?;
    Ok(())
}
