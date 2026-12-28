use crate::{models::*, normalize::*, xml_xlsx, Result};
use calamine::{open_workbook, Data, DataType, Range, Reader, Xlsx};
use chrono::{Days, NaiveDate};
use indexmap::IndexMap;
use regex::Regex;
use std::{
    collections::{BTreeSet, HashMap},
    path::Path,
    sync::LazyLock,
};
pub mod distribution;
pub mod rework;
pub mod worklog;

type Grid = Range<Data>;
fn cell(g: &Grid, r: usize, c: usize) -> &Data {
    g.get_value((r as u32, c as u32)).unwrap_or(&Data::Empty)
}
fn size(g: &Grid) -> (usize, usize) {
    g.end()
        .map_or((0, 0), |(r, c)| (r as usize + 1, c as usize + 1))
}
fn text(v: &Data) -> String {
    match v {
        Data::Empty | Data::Error(_) => String::new(),
        _ => v.to_string().trim().replace("\r\n", "\n"),
    }
}
fn num(v: &Data) -> f64 {
    match v {
        Data::Float(f) => *f,
        Data::Int(i) => *i as f64,
        _ => 0.,
    }
}
fn int(v: &Data) -> Option<i64> {
    static RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"-?\d+").unwrap());
    match v {
        Data::Int(i) => Some(*i),
        Data::Float(f) => Some(f.round_ties_even() as i64),
        Data::String(s) => RE.find(&s.replace(',', ""))?.as_str().parse().ok(),
        _ => None,
    }
}
fn date(v: &Data) -> Option<NaiveDate> {
    match v {
        Data::DateTime(_) | Data::DateTimeIso(_) => v.as_date(),
        Data::String(s) => {
            let s = s.trim().chars().take(10).collect::<String>();
            ["%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y"]
                .iter()
                .find_map(|fmt| NaiveDate::parse_from_str(&s, fmt).ok())
        }
        _ => None,
    }
}
fn header(g: &Grid, r: usize, n: usize) -> Vec<String> {
    (0..n)
        .map(|c| {
            text(cell(g, r, c))
                .to_uppercase()
                .split_whitespace()
                .collect::<Vec<_>>()
                .join(" ")
        })
        .collect()
}
fn visit(
    path: &Path,
    source: xml_xlsx::Source,
    skip: impl Fn(&str) -> bool,
    mut apply: impl FnMut(&str, &Grid, &xml_xlsx::Extras),
) -> Result<()> {
    let mut book: Xlsx<_> = open_workbook(path)?;
    let mut extras = xml_xlsx::read(path, source)?;
    for sheet in book.sheet_names() {
        if skip(&normalize_task(&sheet)) {
            continue;
        }
        let g = book.worksheet_range(&sheet)?;
        apply(&sheet, &g, &extras.remove(&sheet).unwrap_or_default());
    }
    Ok(())
}
pub fn load_dataset(wl: &str, rw: &str, dist: &str, use_cache: bool) -> Result<LoadedDataset> {
    let key = use_cache
        .then(|| crate::cache::path([wl, rw, dist]))
        .flatten();
    if let Some(ds) = key.as_deref().and_then(crate::cache::read) {
        return Ok(ds);
    }
    let (data, (reviews, jobs)) = rayon::join(
        || {
            if wl.is_empty() {
                Ok(LoadedDataset::default())
            } else {
                worklog::parse_worklog(Path::new(wl))
            }
        },
        || {
            rayon::join(
                || {
                    if rw.is_empty() {
                        Ok(vec![])
                    } else {
                        rework::parse_rework(Path::new(rw))
                    }
                },
                || {
                    if Path::new(dist).is_file() {
                        distribution::parse_distribution(Path::new(dist))
                    } else {
                        Ok(vec![])
                    }
                },
            )
        },
    );
    let mut ds = data?;
    ds.worklog_path = wl.into();
    ds.rework_path = rw.into();
    ds.distribution_path = dist.into();
    ds.rework_records = reviews?;
    match jobs {
        Ok(v) => ds.distribution_jobs = v,
        Err(e) => ds
            .warnings
            .push(format!("Không đọc được Distribution Sheet: {e}")),
    }
    rework::resolve_missing_rework_tasks(&mut ds.rework_records, &ds.worklog_blocks);
    filter_active(&mut ds);
    if let Some(p) = key {
        let _ = crate::cache::write(&p, &ds);
    }
    Ok(ds)
}
fn filter_active(ds: &mut LoadedDataset) {
    let mut last = HashMap::<String, NaiveDate>::new();
    let wl = ds
        .worklog_daily
        .iter()
        .filter(|d| d.frames > 0. || d.work_time > 0. || d.bbox > 0)
        .map(|d| (&d.annotator_key, d.date));
    let rw = ds
        .rework_records
        .iter()
        .filter(|r| r.frames > 0. || r.bbox > 0.)
        .filter_map(|r| Some((&r.worker_key, r.date_work.or(r.date_inspect)?)));
    for (key, d) in wl.chain(rw) {
        ds.min_date = Some(ds.min_date.unwrap_or(d).min(d));
        ds.max_date = Some(ds.max_date.unwrap_or(d).max(d));
        let prev = last.entry(key.clone()).or_insert(d);
        *prev = (*prev).max(d);
    }
    let cutoff = ds
        .max_date
        .and_then(|d| d.checked_sub_days(Days::new(60)))
        .unwrap_or(NaiveDate::MIN);
    last.retain(|k, d| *d >= cutoff && !INACTIVE_ANNOTATOR_KEYS.contains(&k.as_str()));
    ds.worklog_daily
        .retain(|d| last.contains_key(&d.annotator_key));
    ds.worklog_blocks
        .retain(|d| last.contains_key(&d.annotator_key));
    ds.worklog_notes
        .retain(|d| last.contains_key(&d.annotator_key));
    ds.rework_records
        .retain(|r| last.contains_key(&r.worker_key));
    let mut tasks = BTreeSet::new();
    for d in &ds.worklog_daily {
        ds.annotators
            .insert(d.annotator_key.clone(), d.annotator_display.clone());
        if !d.task.is_empty() {
            tasks.insert(d.task.clone());
        }
    }
    for r in &ds.rework_records {
        ds.annotators
            .entry(r.worker_key.clone())
            .or_insert_with(|| r.worker_display.clone());
        if !r.task.is_empty() && (r.frames > 0. || r.bbox > 0.) {
            tasks.insert(r.task.clone());
        }
    }
    ds.tasks = tasks.into_iter().collect();
}
