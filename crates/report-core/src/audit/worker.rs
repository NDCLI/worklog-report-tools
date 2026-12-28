use super::*;
use regex::Regex;
use std::sync::LazyLock;

#[derive(Default)]
pub(crate) struct Matches {
    pub diffs: HashMap<Key, Vec<DailyDiffRecord>>,
    pub used: Vec<usize>,
}
fn classify(w: f64, r: f64, b: f64, c: f64) -> (&'static str, &'static str) {
    let missing = if b > 0. && c <= 0. {
        1
    } else if b <= 0. && c > 0. {
        2
    } else {
        0
    };
    let bbox = b > 0. && c > 0. && !close(b, c);
    if r <= 0. && c <= 0. {
        return ("pending_rework", "Chưa có data bên Review");
    }
    if w <= 0. && b <= 0. {
        return ("mismatch", "Có ở Review, thiếu bên Work Log");
    }
    match (!close(w, r), bbox, missing) {
        (true, true, _) => ("mismatch", "Lệch cả Frame & BBOX"),
        (true, _, 1) => ("mismatch", "Lệch Frame (chưa nhập BBOX bên Review)"),
        (true, _, 2) => ("mismatch", "Lệch Frame (chưa nhập BBOX bên Work Log)"),
        (true, _, _) => ("mismatch", "Khớp BBOX, lệch Frame"),
        (_, true, _) => ("mismatch", "Khớp Frame, lệch BBOX (kiểm tra Note)"),
        (_, _, 1) => ("pending_rework", "Chưa nhập BBOX bên Review"),
        (_, _, 2) => ("pending_rework", "Chưa nhập BBOX bên Work Log"),
        _ => ("ok", ""),
    }
}
fn exact_score(b: &Block, r: &Review, state: u8) -> (u8, u8, u8, bool, usize) {
    let job = if r.job_id.is_empty() || b.job_id.is_empty() {
        1
    } else if r.job_id == b.job_id {
        0
    } else {
        2
    };
    let vals = if !close(b.frames, r.frames) {
        3
    } else if b.bbox == 0 || r.bbox == 0. {
        1
    } else if close(b.bbox as f64, r.bbox) {
        0
    } else {
        2
    };
    (state, job, vals, r.date() < Some(b.date), r.row_num)
}
fn siblings_cover(list: &[&Block], r: &Review) -> bool {
    let Some(rng) = r.range() else { return false };
    let siblings: Vec<_> = list
        .iter()
        .filter(|b| compatible(&b.job_id, &r.job_id) && b.range().is_some_and(|s| overlap(s, rng)))
        .collect();
    siblings.len() > 1
        && siblings.iter().filter_map(|b| b.start_frame).min() == r.start_frame
        && siblings.iter().filter_map(|b| b.end_frame).max() == r.end_frame
        && close(siblings.iter().map(|b| b.frames).sum(), r.frames)
        && close(siblings.iter().map(|b| b.bbox as f64).sum(), r.bbox)
}
fn diff(
    index: &DistributionIndex,
    b: &Block,
    rows: &[&Review],
    siblings: &[&Block],
) -> Option<DailyDiffRecord> {
    let (fr, bb) = (
        rows.iter().map(|r| r.frames).sum(),
        rows.iter().map(|r| r.bbox).sum(),
    );
    let wl = fmt_range(b.start_frame, b.end_frame);
    let rw = if b.range().is_none() {
        String::new()
    } else {
        fmt_range(
            rows.iter().filter_map(|r| r.start_frame).min(),
            rows.iter().filter_map(|r| r.end_frame).max(),
        )
    };
    let mut issues = vec![];
    if b.range().is_some() {
        let issue = index.diagnose_worklog_dist(b, rows, &[], false);
        if !issue.is_empty() {
            issues.push(issue)
        }
        let mut seen = HashSet::new();
        for r in rows.iter().filter(|r| seen.insert(&r.job_id)) {
            let issue = index.diagnose_review_dist(r, Some(b), &strip_rew_suffix(&b.task));
            if !issue.is_empty() {
                issues.push(issue)
            }
        }
    }
    let (mut kind, mut reason) = classify(b.frames, fr, b.bbox as f64, bb);
    let start_end = format!("Lệch Frame Start/End (Work Log {wl} ≠ Review {rw})");
    if !rw.is_empty() && wl != rw {
        if rows.len() == 1 && siblings_cover(siblings, rows[0]) {
            kind = "ok";
            reason = "";
        } else {
            kind = "mismatch";
            reason = &start_end
        }
    }
    if kind == "ok" && issues.is_empty() {
        return None;
    }
    if !issues.is_empty() {
        kind = "mismatch"
    }
    if !reason.is_empty() {
        issues.insert(0, reason.to_string())
    }
    Some(DailyDiffRecord {
        date: b.date,
        rw_date: if b.range().is_none() {
            rows.first().and_then(|r| r.date())
        } else {
            rows.iter().filter_map(|r| r.date()).min()
        },
        task: b.task.clone(),
        annotator_key: b.annotator_key.clone(),
        annotator: b.annotator_display.clone(),
        wl_frames: b.frames,
        rw_frames: fr,
        wl_bbox: b.bbox as f64,
        rw_bbox: bb,
        wl_cells: b.loc(),
        rw_rows: locs(rows),
        inspectors: inspectors(rows.iter().map(|r| r.inspector.as_str())),
        reason: issues.join(" | "),
        kind: kind.into(),
        job_id: or(&b.job_id, rows.first().map_or("", |r| &r.job_id)).into(),
        wl_range: wl,
        rw_range: rw,
    })
}
pub(crate) fn match_blocks_with_frame_ranges(
    ds: &LoadedDataset,
    start: NaiveDate,
    end: NaiveDate,
    filters: &Filters,
    index: &DistributionIndex,
) -> Matches {
    let rows = &ds.rework_records;
    let mut result = Matches::default();
    let mut candidates: HashMap<Key, Vec<usize>> = HashMap::new();
    let mut siblings: HashMap<Key, Vec<&Block>> = HashMap::new();
    for (i, r) in rows.iter().enumerate() {
        if filters.person(&r.worker_key) && (r.frames > 0. || r.bbox > 0. || r.range().is_some()) {
            candidates.entry(r.key()).or_default().push(i)
        }
    }
    // 0 = free, 1 = reserved outside period, 2 = already counted.
    let mut state = vec![0u8; rows.len()];
    let mut pending = vec![];
    for b in ds
        .worklog_blocks
        .iter()
        .filter(|b| filters.person(&b.annotator_key))
    {
        siblings.entry(b.key()).or_default().push(b);
        if (start..=end).contains(&b.date) {
            pending.push(b);
            continue;
        }
        let Some(span) = b.range() else { continue };
        let Some(ids) = candidates.get(&b.key()) else {
            continue;
        };
        let exact = ids
            .iter()
            .copied()
            .filter(|&i| {
                state[i] == 0
                    && rows[i].range() == Some(span)
                    && compatible(&b.job_id, &rows[i].job_id)
            })
            .min_by_key(|&i| exact_score(b, &rows[i], 0));
        if let Some(i) = exact {
            state[i] = 1;
            continue;
        }
        if b.job_id.is_empty() {
            continue;
        }
        let splits: Vec<_> = ids
            .iter()
            .copied()
            .filter(|&i| {
                state[i] == 0
                    && rows[i].job_id == b.job_id
                    && rows[i].range().is_some_and(|r| contains(span, r))
            })
            .collect();
        if splits.iter().filter_map(|&i| rows[i].start_frame).min() == b.start_frame
            && splits.iter().filter_map(|&i| rows[i].end_frame).max() == b.end_frame
        {
            for i in splits {
                state[i] = 1
            }
        }
    }
    // Exact ranges have priority over overlaps, then typo and missing-range fallbacks.
    for pass in 1..=3 {
        pending.retain(|&b| {
            let key = b.key();
            let ids = candidates.get(&key).map_or(&[][..], Vec::as_slice);
            let mut selected = vec![];
            match (pass, b.range()) {
                (1, Some(span)) => {
                    if let Some(i) = ids
                        .iter()
                        .copied()
                        .filter(|&i| rows[i].range() == Some(span))
                        .min_by_key(|&i| {
                            (
                                !compatible(&b.job_id, &rows[i].job_id),
                                exact_score(b, &rows[i], state[i]),
                            )
                        })
                    {
                        selected.push(i)
                    }
                }
                (2, Some(span)) => {
                    for &i in ids {
                        let r = &rows[i];
                        if let Some(x) = r.range() {
                            if compatible(&b.job_id, &r.job_id)
                                && overlap(x, span)
                                && (state[i] == 0 || (x != span && contains(x, span)))
                            {
                                selected.push(i)
                            }
                        }
                    }
                }
                (3, rng) if !b.job_id.is_empty() => {
                    let available = ids
                        .iter()
                        .copied()
                        .filter(|&i| state[i] == 0 && rows[i].job_id == b.job_id);
                    if rng.is_none() {
                        selected = available.collect();
                        if let Some(&i) = selected.iter().find(|&&i| {
                            close(rows[i].frames, b.frames)
                                && (b.bbox == 0
                                    || rows[i].bbox == 0.
                                    || close(rows[i].bbox, b.bbox as f64))
                        }) {
                            selected = vec![i]
                        }
                    } else if b.bbox > 0 && b.frames > 0. {
                        if let Some(i) = available
                            .filter(|&i| {
                                close(rows[i].frames, b.frames)
                                    && rows[i].bbox > 0.
                                    && close(rows[i].bbox, b.bbox as f64)
                            })
                            .min_by_key(|&i| (rows[i].date() < Some(b.date), rows[i].row_num))
                        {
                            selected.push(i)
                        }
                    }
                }
                _ => {}
            }
            if selected.is_empty() && pass != 3 {
                return true;
            }
            let mut matched = vec![];
            for i in selected {
                matched.push(&rows[i]);
                if state[i] != 2 {
                    state[i] = 2;
                    result.used.push(i)
                }
            }
            if let Some(d) = diff(index, b, &matched, &siblings[&key]) {
                result.diffs.entry(key).or_default().push(d)
            }
            false
        });
    }
    // Pass 5: review-only distribution errors, without charging unpaired rows.
    if !ds.distribution_jobs.is_empty() {
        for (i, r) in rows.iter().enumerate() {
            if state[i] == 2 || !filters.person(&r.worker_key) || r.job_id.is_empty() {
                continue;
            }
            let Some(date) = r
                .date_work
                .or(r.date_inspect)
                .filter(|d| (start..=end).contains(d))
            else {
                continue;
            };
            let reason = index.diagnose_review_dist(r, None, &strip_rew_suffix(&r.task));
            if !reason.is_empty() {
                result
                    .diffs
                    .entry(r.key())
                    .or_default()
                    .push(DailyDiffRecord {
                        date,
                        rw_date: r.date(),
                        task: r.task.clone(),
                        annotator_key: r.worker_key.clone(),
                        annotator: r.worker_display.clone(),
                        rw_frames: r.frames,
                        rw_bbox: r.bbox,
                        rw_rows: locs(&[r]),
                        inspectors: inspectors(std::iter::once(r.inspector.as_str())),
                        reason,
                        kind: "mismatch".into(),
                        job_id: r.job_id.clone(),
                        rw_range: fmt_range(r.start_frame, r.end_frame),
                        ..Default::default()
                    })
            }
        }
    }
    result
}
pub fn merge_job_id_diff_rows(rows: &[DailyDiffRecord]) -> Vec<DailyDiffRecord> {
    static LOC: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^[^;]+!R\d+$").unwrap());
    let parse = |s: &str| -> Option<Span> {
        let (a, b) = s.split_once('~')?;
        Some(ordered(a.parse().ok()?, b.parse().ok()?))
    };
    let mut groups = HashMap::new();
    let mut out: BTreeMap<_, _> = rows.iter().cloned().enumerate().collect();
    for (i, r) in rows.iter().enumerate() {
        if r.kind == "pending_rework"
            || r.reason.contains(" | ")
            || !(r.reason.starts_with("Work Log · Sai ID Job:")
                || r.reason.starts_with("Sai ID Job Work Log:"))
            || !LOC.is_match(&r.rw_rows)
        {
            continue;
        }
        let Some(span) = parse(&r.wl_range) else {
            continue;
        };
        if Some(span) == parse(&r.rw_range) {
            groups
                .entry((&r.annotator_key, &r.task, &r.job_id, &r.reason))
                .or_insert_with(Vec::new)
                .push((span, i))
        }
    }
    for list in groups.values_mut() {
        list.sort_unstable();
        if list.windows(2).any(|x| x[0].0 .1 >= x[1].0 .0) {
            continue;
        }
        for run in list.chunk_by(|a, b| a.0 .1.checked_add(1) == Some(b.0 .0)) {
            if run.len() < 2 {
                continue;
            }
            let mut indices: Vec<_> = run.iter().map(|x| x.1).collect();
            indices.sort_unstable();
            let group: Vec<_> = indices.iter().map(|&i| &rows[i]).collect();
            if group
                .iter()
                .map(|r| &r.rw_rows)
                .collect::<HashSet<_>>()
                .len()
                != run.len()
            {
                continue;
            }
            let mut item = (*group.iter().min_by_key(|r| r.date).unwrap()).clone();
            item.rw_date = group.iter().filter_map(|r| r.rw_date).min();
            item.wl_frames = group.iter().map(|r| r.wl_frames).sum();
            item.rw_frames = group.iter().map(|r| r.rw_frames).sum();
            item.wl_bbox = group.iter().map(|r| r.wl_bbox).sum();
            item.rw_bbox = group.iter().map(|r| r.rw_bbox).sum();
            item.wl_range = format!("{}~{}", run[0].0 .0, run.last().unwrap().0 .1);
            item.rw_range = item.wl_range.clone();
            item.inspectors = inspectors(
                group
                    .iter()
                    .flat_map(|r| r.inspectors.iter().map(String::as_str)),
            );
            out.insert(indices[0], item);
            for i in &indices[1..] {
                out.remove(i);
            }
        }
    }
    out.into_values().collect()
}
