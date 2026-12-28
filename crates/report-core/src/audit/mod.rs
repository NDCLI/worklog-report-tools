use crate::{models::*, normalize::*};
use chrono::NaiveDate;
use distribution::DistributionIndex;
use indexmap::IndexMap;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

pub mod distribution;
pub mod reviewer;
pub mod worker;
type Key = (String, String);
type Block = WorklogBlockRecord;
type Review = ReworkRecord;
type Span = (i64, i64);
fn ordered(a: i64, b: i64) -> Span {
    (a.min(b), a.max(b))
}
fn overlap(a: Span, b: Span) -> bool {
    a.0.max(b.0) <= a.1.min(b.1)
}
fn contains(a: Span, b: Span) -> bool {
    a.0 <= b.0 && a.1 >= b.1
}
fn close(a: f64, b: f64) -> bool {
    (a - b).abs() <= 1e-6
}
fn fmt_range(a: Option<i64>, b: Option<i64>) -> String {
    match (a, b) {
        (Some(a), Some(b)) => format!("{a}~{b}"),
        (Some(a), None) => format!("{a}~?"),
        (None, Some(b)) => format!("?~{b}"),
        _ => String::new(),
    }
}
impl Block {
    fn range(&self) -> Option<Span> {
        Some((self.start_frame?, self.end_frame?))
    }
    fn loc(&self) -> String {
        format!("{}!{}", self.sheet_name, self.cell_ref)
    }
    fn key(&self) -> Key {
        (self.annotator_key.clone(), self.task.clone())
    }
    fn reviewer_key(&self) -> Key {
        (self.annotator_key.clone(), strip_rew_suffix(&self.task))
    }
}
impl Review {
    fn range(&self) -> Option<Span> {
        Some((self.start_frame?, self.end_frame?))
    }
    fn date(&self) -> Option<NaiveDate> {
        self.date_inspect.or(self.date_work)
    }
    fn key(&self) -> Key {
        (self.worker_key.clone(), self.task.clone())
    }
    fn reviewer_key(&self) -> Key {
        (
            normalize_annotator_key(&self.inspector),
            strip_rew_suffix(&self.task),
        )
    }
}
fn locs(rows: &[&Review]) -> String {
    let mut by_sheet: IndexMap<&str, Vec<usize>> = IndexMap::new();
    for r in rows {
        let name = r.sheet_name.split('(').next().unwrap_or("").trim();
        by_sheet
            .entry(if name.is_empty() { &r.sheet_name } else { name })
            .or_default()
            .push(r.row_num);
    }
    by_sheet
        .into_iter()
        .map(|(s, nums)| {
            let suffix = if nums.len() > 5 { "..." } else { "" };
            let ids = nums
                .into_iter()
                .collect::<BTreeSet<_>>()
                .into_iter()
                .take(5)
                .map(|n| format!("R{n}"))
                .collect::<Vec<_>>()
                .join(",");
            format!("{s}!{ids}{suffix}")
        })
        .collect::<Vec<_>>()
        .join("; ")
}
fn inspectors<'a>(names: impl Iterator<Item = &'a str>) -> Vec<String> {
    let mut unique = HashMap::new();
    for name in names {
        let display = display_annotator_name(name);
        if display.is_empty() {
            continue;
        }
        let k = normalize_annotator_key(name);
        unique
            .entry(if k.is_empty() {
                display.to_lowercase()
            } else {
                k
            })
            .or_insert(display);
    }
    let mut out: Vec<_> = unique.into_values().collect();
    out.sort();
    out
}
#[derive(Default)]
pub struct Filters {
    pub people: Option<HashSet<String>>,
    pub tasks: Option<HashSet<String>>,
}
impl Filters {
    pub fn person(&self, key: &str) -> bool {
        self.people.as_ref().is_none_or(|v| v.contains(key))
    }
    pub fn task(&self, key: &str) -> bool {
        self.tasks.as_ref().is_none_or(|v| v.contains(key))
    }
}
fn compatible(a: &str, b: &str) -> bool {
    a.is_empty() || b.is_empty() || a == b
}
fn or<'a>(a: &'a str, b: &'a str) -> &'a str {
    if a.is_empty() {
        b
    } else {
        a
    }
}
