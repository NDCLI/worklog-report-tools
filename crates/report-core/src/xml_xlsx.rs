//! Parts omitted from calamine's cell grid. Resolve OOXML relationship paths
//! relative to their owning part, never reading targets outside the archive.
use crate::Result;
use indexmap::IndexMap;
use quick_xml::{
    events::{BytesStart, Event},
    Reader,
};
use std::{collections::HashMap, fs::File, io::Read, path::Path};
use zip::{result::ZipError, ZipArchive};

#[derive(Default)]
pub struct Extras {
    pub comments: IndexMap<String, String>,
    pub merges: Vec<Rect>,
    pub links: Vec<(Rect, String)>,
}
#[derive(Clone, Copy)]
pub struct Rect {
    pub top: usize,
    pub left: usize,
    pub bottom: usize,
    pub right: usize,
}
fn addr(s: &str) -> Option<(usize, usize)> {
    let s = s.replace('$', "");
    let i = s.find(|ch: char| ch.is_ascii_digit())?;
    let c = s[..i].bytes().try_fold(0usize, |n, b| {
        if b.is_ascii_uppercase() {
            n.checked_mul(26)?.checked_add((b - 64) as usize)
        } else {
            None
        }
    })?;
    let r: usize = s[i..].parse().ok()?;
    if !(1..=1048576).contains(&r) || !(1..=16384).contains(&c) {
        return None;
    }
    Some((r - 1, c - 1))
}
fn rect(s: &str) -> Option<Rect> {
    let (a, b) = s.split_once(':').unwrap_or((s, s));
    let (top, left) = addr(a)?;
    let (bottom, right) = addr(b)?;
    Some(Rect {
        top,
        left,
        bottom,
        right,
    })
}
fn resolve(dir: &str, path: &str) -> String {
    let mut parts = if path.starts_with('/') || path.starts_with("xl/") {
        Vec::new()
    } else {
        dir.split('/').collect()
    };
    for p in path.split('/') {
        match p {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(p),
        }
    }
    parts.join("/")
}
fn attr(tag: &BytesStart<'_>, key: &[u8]) -> String {
    tag.attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == key)
        .and_then(|a| a.unescape_value().ok().map(|v| v.into_owned()))
        .unwrap_or_default()
}
fn part(z: &mut ZipArchive<File>, name: &str) -> Result<String> {
    let mut data = String::new();
    match z.by_name(name) {
        Ok(f) => {
            f.take(256 * 1024 * 1024).read_to_string(&mut data)?;
        }
        Err(ZipError::FileNotFound) => {}
        Err(e) => return Err(e.into()),
    }
    // XML 1.0 end-of-line handling, before unescaping character references.
    Ok(data.replace("\r\n", "\n").replace('\r', "\n"))
}
fn tags(xml: &str, mut visit: impl FnMut(&[u8], &BytesStart<'_>)) -> Result<()> {
    let mut rd = Reader::from_str(xml);
    loop {
        match rd.read_event()? {
            Event::Start(t) | Event::Empty(t) => visit(t.local_name().as_ref(), &t),
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}
fn relations(xml: &str) -> Result<IndexMap<String, (String, String)>> {
    let mut rel = IndexMap::new();
    tags(xml, |name, t| {
        if name == b"Relationship" {
            rel.insert(
                attr(t, b"Id"),
                (attr(t, b"Target"), attr(t, b"Type").to_lowercase()),
            );
        }
    })?;
    Ok(rel)
}
fn comments(xml: &str, map: &mut IndexMap<String, String>, threaded: bool) -> Result<()> {
    let mut rd = Reader::from_str(xml);
    let mut cell = String::new();
    let mut note = String::new();
    let mut in_text = false;
    loop {
        match rd.read_event()? {
            Event::Start(t) => match t.local_name().as_ref() {
                b"comment" | b"threadedComment" => {
                    cell = attr(&t, b"ref");
                    note.clear();
                }
                b"text" => in_text = true,
                _ => {}
            },
            Event::Text(t) if in_text => note.push_str(&t.unescape()?),
            Event::CData(t) if in_text => note.push_str(&String::from_utf8_lossy(&t)),
            Event::End(t) => match t.local_name().as_ref() {
                b"text" => in_text = false,
                b"comment" | b"threadedComment" if !cell.is_empty() && !note.trim().is_empty() => {
                    let v = map.entry(std::mem::take(&mut cell)).or_default();
                    if threaded && !v.is_empty() {
                        v.push('\n')
                    } else {
                        v.clear()
                    }
                    v.push_str(note.trim());
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(())
}
#[derive(Clone, Copy, PartialEq)]
pub enum Source {
    Worklog,
    Rework,
    Distribution,
}
pub fn read(path: &Path, source: Source) -> Result<HashMap<String, Extras>> {
    let mut z = ZipArchive::new(File::open(path)?)?;
    let rel = relations(&part(&mut z, "xl/_rels/workbook.xml.rels")?)?;
    let mut sheets = vec![];
    tags(&part(&mut z, "xl/workbook.xml")?, |name, t| {
        if name == b"sheet" {
            if let Some((p, _)) = rel.get(&attr(t, b"id")) {
                sheets.push((attr(t, b"name"), resolve("xl", p)))
            }
        }
    })?;
    let mut out = HashMap::new();
    for (s, p) in sheets {
        let Some((dir, file)) = p.rsplit_once('/') else {
            continue;
        };
        let rel = relations(&part(&mut z, &format!("{dir}/_rels/{file}.rels"))?)?;
        let mut extra = Extras::default();
        if source == Source::Distribution {
            tags(&part(&mut z, &p)?, |name, t| {
                if !matches!(name, b"mergeCell" | b"hyperlink") {
                    return;
                }
                let Some(r) = rect(&attr(t, b"ref")) else {
                    return;
                };
                if name == b"mergeCell" {
                    extra.merges.push(r)
                } else {
                    let mut link = rel
                        .get(&attr(t, b"id"))
                        .map(|v| v.0.clone())
                        .unwrap_or_default();
                    if link.is_empty() {
                        link = attr(t, b"location")
                    }
                    if link.is_empty() {
                        link = attr(t, b"display")
                    }
                    if !link.is_empty() {
                        extra.links.push((r, link))
                    }
                }
            })?;
        } else {
            let mut threads = IndexMap::new();
            for (target, kind) in rel.values().filter(|(_, k)| k.contains("comment")) {
                let xml = part(&mut z, &resolve(dir, target))?;
                // Work Log BBOX counts use the thread text. For Rework retain
                // v2.20's rendered legacy note for singular relationship types.
                if kind.contains("threadedcomments")
                    || (source == Source::Worklog && kind.contains("threadedcomment"))
                {
                    comments(&xml, &mut threads, true)?
                } else if !kind.contains("threadedcomment") {
                    comments(&xml, &mut extra.comments, false)?
                }
            }
            extra.comments.extend(threads);
        }
        out.insert(s, extra);
    }
    Ok(out)
}
