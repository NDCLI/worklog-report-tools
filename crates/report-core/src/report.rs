use crate::{
    audit::{distribution::DistributionIndex, reviewer, worker, Filters},
    models::*,
    normalize::*,
};
use chrono::NaiveDate;
use std::collections::{BTreeMap, HashMap};
fn order(task: &str) -> (bool, usize, &str) {
    let key = task.strip_suffix("_REW").unwrap_or(task);
    (
        task.ends_with("_REW"),
        ["OD", "SSEG", "PFE", "ANPR"]
            .iter()
            .position(|&v| key == v)
            .unwrap_or(99),
        task,
    )
}
pub fn ratio(a: f64, b: f64) -> f64 {
    if b > 0. {
        a / b
    } else {
        0.
    }
}
impl AggregatedRow {
    pub fn is_reviewer(&self) -> bool {
        FIRST_REVIEWER_KEYS.contains(&self.annotator_key.as_str()) || self.task.ends_with("_REW")
    }
    pub fn error_rate(&self) -> f64 {
        100. * ratio(
            if self.is_reviewer() {
                self.err_second
            } else {
                self.err_first + self.err_second
            },
            self.work_load,
        )
    }
    fn add(&mut self, r: &Self) {
        self.work_load += r.work_load;
        self.work_bbox += r.work_bbox;
        self.work_time += r.work_time;
        self.err_first += r.err_first;
        self.err_second += r.err_second;
        self.err_first_bbox += r.err_first_bbox;
        self.err_second_bbox += r.err_second_bbox;
        self.wl_frames += r.wl_frames;
        self.wl_bbox += r.wl_bbox;
        self.rw_frames += r.rw_frames;
        self.rw_bbox += r.rw_bbox;
        self.note_count += r.note_count;
        self.daily_diffs.extend_from_slice(&r.daily_diffs);
    }
}
impl InspectorSummary {
    pub fn error_rate(&self) -> f64 {
        100. * ratio(self.total_err_second, self.total_work_load)
    }
    pub fn recall(&self) -> f64 {
        let d = self.total_err_first + self.total_err_second;
        if d > 0. {
            self.total_err_first / d * 100.
        } else {
            100.
        }
    }
}
fn aggregate(report: &mut ReportResult) {
    let mut people: BTreeMap<String, AggregatedRow> = BTreeMap::new();
    let mut tasks: BTreeMap<String, TaskSummary> = BTreeMap::new();
    for r in &report.all_rows {
        let a = people
            .entry(r.annotator_key.clone())
            .or_insert_with(|| AggregatedRow {
                annotator_key: r.annotator_key.clone(),
                annotator: r.annotator.clone(),
                ..Default::default()
            });
        a.add(r);
        if !a.task.is_empty() {
            a.task.push_str(", ")
        }
        a.task.push_str(&r.task);
        let g = tasks.entry(r.task.clone()).or_insert_with(|| TaskSummary {
            task: r.task.clone(),
            ..Default::default()
        });
        g.rows.push(r.clone());
        g.total_work_load += r.work_load;
        g.total_work_bbox += r.work_bbox;
        g.total_work_time += r.work_time;
        g.total_err_first += r.err_first;
        g.total_err_second += r.err_second;
        g.total_err_first_bbox += r.err_first_bbox;
        g.total_err_second_bbox += r.err_second_bbox;
    }
    report.annotator_rows = people.into_values().collect();
    for a in &mut report.annotator_rows {
        a.daily_diffs
            .sort_by(|a, b| (a.date, &a.task).cmp(&(b.date, &b.task)))
    }
    report
        .annotator_rows
        .sort_by_key(|r| (r.is_reviewer(), r.annotator.to_uppercase()));
    report.task_groups = tasks.into_values().collect();
    report
        .task_groups
        .sort_by(|a, b| order(&a.task).cmp(&order(&b.task)));
    for t in &mut report.task_groups {
        t.rows.sort_by_key(|r| r.annotator.to_uppercase())
    }
    report.all_rows.sort_by(|a, b| {
        order(&a.task)
            .cmp(&order(&b.task))
            .then_with(|| a.annotator.to_uppercase().cmp(&b.annotator.to_uppercase()))
    });
    report.daily_diffs = report
        .all_rows
        .iter()
        .flat_map(|r| r.daily_diffs.iter().cloned())
        .collect();
    report.daily_diffs.sort_by_key(|d| {
        (
            d.kind != "mismatch",
            d.annotator.to_uppercase(),
            d.date,
            d.task.clone(),
        )
    });
}
fn inspectors(rows: HashMap<(String, String), InspectorWorkerRow>) -> Vec<InspectorSummary> {
    let mut groups = BTreeMap::<String, InspectorSummary>::new();
    for r in rows.into_values() {
        if r.work_load == 0. && r.work_bbox == 0. && r.work_time == 0. {
            continue;
        }
        let g = groups
            .entry(r.inspector.clone())
            .or_insert_with(|| InspectorSummary {
                inspector_key: r.inspector_key.clone(),
                inspector: r.inspector.clone(),
                ..Default::default()
            });
        g.rows.push(r);
    }
    for g in groups.values_mut() {
        g.rows.sort_by_key(|r| r.annotator.to_uppercase());
        for r in &g.rows {
            g.total_work_load += r.work_load;
            g.total_work_bbox += r.work_bbox;
            g.total_work_time += r.work_time;
            g.total_err_first += r.err_first;
            g.total_err_second += r.err_second;
            g.total_err_first_bbox += r.err_first_bbox;
            g.total_err_second_bbox += r.err_second_bbox;
        }
    }
    groups.into_values().collect()
}
pub fn build_report(
    ds: &LoadedDataset,
    start: NaiveDate,
    end: NaiveDate,
    filters: &Filters,
    mode: &str,
) -> ReportResult {
    let mut result = ReportResult {
        start_date: start,
        end_date: end,
        source_mode: mode.into(),
        rework_date_mode: "col_v".into(),
        ..Default::default()
    };
    let mut rows = BTreeMap::<(String, String), AggregatedRow>::new();
    let period = start..=end;
    for d in &ds.worklog_daily {
        if !period.contains(&d.date) || !filters.person(&d.annotator_key) || !filters.task(&d.task)
        {
            continue;
        }
        let r = rows
            .entry((d.annotator_key.clone(), d.task.clone()))
            .or_default();
        r.wl_frames += d.frames;
        r.wl_bbox += d.bbox as f64;
        r.work_time += d.work_time;
    }
    for n in &ds.worklog_notes {
        if !period.contains(&n.date) || !filters.person(&n.annotator_key) || !filters.task(&n.task)
        {
            continue;
        }
        rows.entry((n.annotator_key.clone(), n.task.clone()))
            .or_default()
            .note_count += 1;
        result.filtered_notes.push(n.clone());
    }
    result.filtered_notes.sort_by(|a, b| {
        (&a.annotator_display, a.date, &a.task).cmp(&(&b.annotator_display, b.date, &b.task))
    });
    let idx = DistributionIndex::new(&ds.distribution_jobs, &ds.worklog_blocks);
    let mut matches = worker::match_blocks_with_frame_ranges(ds, start, end, filters, &idx);
    let mut inspector_rows = HashMap::new();
    let display = |key: &str| {
        ds.annotators
            .get(key)
            .cloned()
            .unwrap_or_else(|| display_annotator_name(key))
    };
    for i in matches.used {
        let rec = &ds.rework_records[i];
        if !filters.task(&rec.task) {
            continue;
        }
        let r = rows
            .entry((rec.worker_key.clone(), rec.task.clone()))
            .or_default();
        r.rw_frames += rec.frames;
        r.rw_bbox += rec.bbox;
        r.err_first += rec.err_first;
        r.err_second += rec.err_second;
        r.err_first_bbox += rec.err_first_bbox;
        r.err_second_bbox += rec.err_second_bbox;
        let k = normalize_annotator_key(&rec.inspector);
        if !FIRST_REVIEWER_KEYS.contains(&k.as_str()) {
            continue;
        }
        let ir = inspector_rows
            .entry((k.clone(), rec.worker_key.clone()))
            .or_insert_with(|| InspectorWorkerRow {
                inspector: display_annotator_name(&k),
                inspector_key: k,
                annotator: display(&rec.worker_key),
                annotator_key: rec.worker_key.clone(),
                ..Default::default()
            });
        ir.work_load += rec.frames;
        ir.work_bbox += rec.bbox;
        ir.work_time += rec.work_time;
        ir.err_first += rec.err_first;
        ir.err_second += rec.err_second;
        ir.err_first_bbox += rec.err_first_bbox;
        ir.err_second_bbox += rec.err_second_bbox;
    }
    for (key, mut r) in rows {
        (r.work_load, r.work_bbox) = if mode == "worklog" {
            (r.wl_frames, r.wl_bbox)
        } else {
            (r.rw_frames, r.rw_bbox)
        };
        if [
            r.work_load,
            r.work_bbox,
            r.work_time,
            r.err_first,
            r.err_second,
            r.wl_frames,
            r.rw_frames,
        ]
        .iter()
        .all(|&v| v == 0.)
        {
            continue;
        }
        r.daily_diffs = matches.diffs.remove(&key).unwrap_or_default();
        r.daily_diffs.sort_by_key(|d| d.date);
        r.annotator = display(&key.0);
        r.annotator_key = key.0;
        r.task = key.1;
        result.all_rows.push(r);
    }
    aggregate(&mut result);
    result.inspector_groups = inspectors(inspector_rows);
    reviewer::build_reviewer_audit(ds, &mut result, filters);
    result
}

#[derive(serde::Serialize, Clone)]
pub struct Rank<'a> {
    pub name: &'a str,
    pub load: f64,
    pub bbox: f64,
    pub error: f64,
    pub score: f64,
}
pub fn ranking(report: &ReportResult, inspectors: bool, performance: bool) -> Vec<Rank<'_>> {
    let mut rows: Vec<_> = if inspectors {
        report
            .inspector_groups
            .iter()
            .filter(|g| g.total_work_load > 0.)
            .map(|g| Rank {
                name: &g.inspector,
                load: g.total_work_load,
                bbox: g.total_work_bbox,
                error: g.error_rate(),
                score: 0.,
            })
            .collect()
    } else {
        report
            .annotator_rows
            .iter()
            .filter(|r| !r.is_reviewer() && r.work_load > 0.)
            .map(|r| Rank {
                name: &r.annotator,
                load: r.work_load,
                bbox: r.work_bbox,
                error: r.error_rate(),
                score: 0.,
            })
            .collect()
    };
    let min = rows.iter().map(|r| r.error).fold(f64::INFINITY, f64::min);
    let max = rows
        .iter()
        .map(|r| r.error)
        .fold(f64::NEG_INFINITY, f64::max);
    let load = rows.iter().map(|r| r.load).fold(0., f64::max);
    let bbox = rows.iter().map(|r| r.bbox).fold(0., f64::max);
    for r in &mut rows {
        let q = if max > min {
            (max - r.error) / (max - min) * 100.
        } else {
            100.
        };
        let vf = ratio(r.load, load) * 100.;
        let vb = if bbox > 0. { r.bbox / bbox * 100. } else { vf };
        r.score = 0.5 * q + 0.25 * (vf + vb);
    }
    rows.sort_by(|a, b| {
        let primary = if performance {
            b.score.total_cmp(&a.score)
        } else {
            std::cmp::Ordering::Equal
        };
        primary
            .then_with(|| a.error.total_cmp(&b.error))
            .then_with(|| b.load.total_cmp(&a.load))
            .then_with(|| a.name.to_uppercase().cmp(&b.name.to_uppercase()))
    });
    rows
}
