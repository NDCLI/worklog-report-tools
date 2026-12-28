use super::*;

// References into the source vectors are identified by stable indices, so
// identical rows at different sheet locations remain distinct.
trait Candidate {
    fn id(&self) -> &str;
    fn span(&self) -> Option<Span>;
    fn values(&self) -> (f64, f64);
    fn name(&self) -> &str {
        ""
    }
    fn order(&self) -> (Option<NaiveDate>, usize);
}
impl Candidate for Review {
    fn id(&self) -> &str {
        &self.job_id
    }
    fn span(&self) -> Option<Span> {
        self.range()
    }
    fn values(&self) -> (f64, f64) {
        (self.frames, self.bbox)
    }
    fn order(&self) -> (Option<NaiveDate>, usize) {
        (self.date(), self.row_num)
    }
}
impl Candidate for Block {
    fn id(&self) -> &str {
        &self.job_id
    }
    fn span(&self) -> Option<Span> {
        self.range()
    }
    fn values(&self) -> (f64, f64) {
        (self.frames, self.bbox as f64)
    }
    fn name(&self) -> &str {
        &self.job_name
    }
    fn order(&self) -> (Option<NaiveDate>, usize) {
        (Some(self.date), 0)
    }
}
#[derive(Default)]
struct Policy<'a> {
    state: &'a [u8],
    single: bool,
    exact_only: bool,
    alt: HashSet<&'a str>,
}
fn tiered_match<T: Candidate>(
    b: &Block,
    rows: &[T],
    ids: &[usize],
    policy: &Policy,
) -> (Vec<usize>, u8) {
    let name = clean_job_name(&b.job_name);
    let mut best = 100;
    let mut hits = vec![];
    for &i in ids {
        let c = &rows[i];
        let same = !b.job_id.is_empty() && b.job_id == c.id();
        let alt = !c.id().is_empty() && policy.alt.contains(c.id());
        let no_conflict = compatible(&b.job_id, c.id()) || alt;
        let free = policy.state.get(i).copied().unwrap_or(0) == 0;
        let exact = b.range().is_some() && b.range() == c.span();
        let overlap = b.range().zip(c.span()).is_some_and(|(a, z)| overlap(a, z));
        let (fr, bb) = c.values();
        let exact_vals = b.frames > 0.
            && b.bbox > 0
            && bb > 0.
            && close(fr, b.frames)
            && close(bb, b.bbox as f64);
        let priority = if b.range().is_none() {
            if !free || policy.exact_only || !(same || alt) {
                continue;
            }
            if same {
                40
            } else {
                41
            }
        } else if exact && same {
            10
        } else if exact && alt {
            11
        } else if exact {
            let other = clean_job_name(c.name());
            let loose = name.is_empty()
                || other.is_empty()
                || name == other
                || b.job_id.is_empty()
                || c.id().is_empty();
            if no_conflict && loose {
                20
            } else if exact_vals {
                21
            } else if loose {
                22
            } else {
                continue;
            }
        } else if !free || policy.exact_only {
            continue;
        } else if overlap && same {
            30
        } else if overlap && alt {
            31
        } else if exact_vals && same {
            40
        } else if exact_vals && alt {
            41
        } else if overlap && no_conflict && !name.is_empty() && clean_job_name(c.name()) == name {
            50
        } else {
            continue;
        };
        if priority < best {
            hits.clear();
            best = priority
        }
        if priority == best {
            hits.push(i)
        }
    }
    if hits.is_empty() {
        return (hits, 0);
    }
    let tier = best / 10;
    if policy.single && hits.len() > 1 && !matches!(tier, 3 | 5) {
        let chosen = hits
            .iter()
            .copied()
            .min_by_key(|&i| {
                let (fr, bb) = rows[i].values();
                let (date, row) = rows[i].order();
                let penalty = if !close(fr, b.frames) {
                    2
                } else if b.bbox > 0 && bb > 0. && close(bb, b.bbox as f64) {
                    0
                } else {
                    1
                };
                (policy.state[i], penalty, date < Some(b.date), row)
            })
            .unwrap();
        hits = vec![chosen];
    }
    (hits, tier)
}
fn names<'a>(values: impl Iterator<Item = &'a str>) -> String {
    values
        .collect::<BTreeSet<_>>()
        .into_iter()
        .collect::<Vec<_>>()
        .join(", ")
}
fn compare(
    b: &Block,
    rws: &[&Review],
    anns: &[&Block],
    tier: u8,
    idx: &DistributionIndex,
) -> Option<ReviewerDiffRecord> {
    let wl = fmt_range(b.start_frame, b.end_frame);
    let rw = fmt_range(
        rws.iter().filter_map(|r| r.start_frame).min(),
        rws.iter().filter_map(|r| r.end_frame).max(),
    );
    let ann = fmt_range(
        anns.iter().filter_map(|r| r.start_frame).min(),
        anns.iter().filter_map(|r| r.end_frame).max(),
    );
    let (fr, bb) = (
        rws.iter().map(|r| r.frames).sum::<f64>(),
        rws.iter().map(|r| r.bbox).sum::<f64>(),
    );
    let (af, ab) = (
        anns.iter().map(|a| a.frames).sum::<f64>(),
        anns.iter().map(|a| a.bbox as f64).sum::<f64>(),
    );
    let mut reasons = vec![];
    let mut kind = "ok";
    if rws.is_empty() {
        kind = "pending_rework";
        reasons.push("Chưa có data bên Review".into())
    }
    for (side, empty, rng, frames, bbox, check_range) in [
        ("Review", rws.is_empty(), &rw, fr, bb, true),
        ("WL Annotator", anns.is_empty(), &ann, af, ab, tier == 4),
    ] {
        if empty {
            continue;
        }
        let before = reasons.len();
        if check_range && !wl.is_empty() && !rng.is_empty() && wl != *rng {
            reasons.push(format!("Lệch Start/End vs {side} ({wl} ≠ {rng})"))
        }
        if !close(b.frames, frames) {
            reasons.push(format!(
                "Lệch Frame vs {side} ({} ≠ {})",
                b.frames as i64, frames as i64
            ))
        }
        if b.bbox > 0 && bbox > 0. && !close(b.bbox as f64, bbox) {
            reasons.push(format!(
                "Lệch BBOX vs {side} ({} ≠ {})",
                b.bbox, bbox as i64
            ))
        }
        if reasons.len() != before {
            kind = "mismatch"
        }
    }
    if anns.is_empty() && b.range().is_some() {
        if kind == "ok" {
            kind = "mismatch"
        }
        reasons.push("Không tìm thấy block tương ứng ở WL Annotator".into())
    }
    let issue = idx.diagnose_worklog_dist(b, rws, anns, true);
    if !issue.is_empty() {
        kind = "mismatch";
        reasons.push(issue)
    }
    if kind == "ok" {
        return None;
    }
    let annotator = if !anns.is_empty() {
        names(anns.iter().map(|a| a.annotator_display.as_str()))
    } else if !rws.is_empty() {
        names(rws.iter().map(|r| r.worker_display.as_str()))
    } else {
        "—".into()
    };
    Some(ReviewerDiffRecord {
        date: b.date,
        rw_date: rws.iter().filter_map(|r| r.date()).min(),
        inspector_key: b.annotator_key.clone(),
        inspector: b.annotator_display.clone(),
        annotator,
        task: strip_rew_suffix(&b.task),
        job_id: or(&b.job_id, rws.first().map_or("", |r| &r.job_id)).into(),
        wl_range: wl,
        rw_range: rw,
        ann_range: ann,
        wl_frames: b.frames,
        rw_frames: fr,
        ann_frames: af,
        wl_bbox: b.bbox as f64,
        rw_bbox: bb,
        ann_bbox: ab,
        wl_cells: b.loc(),
        rw_rows: locs(rws),
        ann_cells: anns.iter().map(|b| b.loc()).collect::<Vec<_>>().join(", "),
        reason: reasons.join(" | "),
        kind: kind.into(),
    })
}
pub(crate) fn build_reviewer_audit(ds: &LoadedDataset, report: &mut ReportResult, f: &Filters) {
    let period = report.start_date..=report.end_date;
    let included = |s: &str| f.task(s) || f.task(&strip_rew_suffix(s));
    let mut totals = HashMap::<Key, ReviewerAuditSummaryRow>::new();
    for d in ds
        .reviewer_worklog_daily
        .iter()
        .filter(|d| period.contains(&d.date) && included(&d.task))
    {
        let row = totals
            .entry((d.annotator_key.clone(), strip_rew_suffix(&d.task)))
            .or_default();
        row.wl_frames += d.frames;
        row.wl_bbox += d.bbox as f64;
        row.wl_time += d.work_time;
    }
    for n in ds
        .reviewer_worklog_notes
        .iter()
        .filter(|n| period.contains(&n.date) && included(&n.task))
    {
        if let Some(row) = totals.get_mut(&(n.annotator_key.clone(), strip_rew_suffix(&n.task))) {
            row.note_count += 1
        }
        report.reviewer_notes.push(n.clone())
    }
    report.reviewer_notes.sort_by(|a, b| {
        (&a.annotator_display, a.date, &a.task).cmp(&(&b.annotator_display, b.date, &b.task))
    });
    let idx = DistributionIndex::new(&ds.distribution_jobs, &ds.reviewer_worklog_blocks);
    let rows = &ds.rework_records;
    let blocks = &ds.worklog_blocks;
    let mut candidates = HashMap::<Key, Vec<usize>>::new();
    let mut by_task = HashMap::<String, Vec<usize>>::new();
    let mut by_reviewer = HashMap::<Key, Vec<&Block>>::new();
    for (i, r) in rows.iter().enumerate() {
        let k = r.reviewer_key();
        if FIRST_REVIEWER_KEYS.contains(&k.0.as_str()) {
            candidates.entry(k).or_default().push(i)
        }
    }
    for (i, b) in blocks.iter().enumerate() {
        by_task
            .entry(strip_rew_suffix(&b.task))
            .or_default()
            .push(i)
    }
    let mut state = vec![0; rows.len()];
    let mut selected = vec![];
    for b in &ds.reviewer_worklog_blocks {
        let key = b.reviewer_key();
        by_reviewer.entry(key.clone()).or_default().push(b);
        if period.contains(&b.date) {
            if included(&b.task) {
                selected.push((b, key, Vec::new()))
            }
        } else if b.range().is_some() {
            let policy = Policy {
                state: &state,
                single: true,
                exact_only: true,
                ..Default::default()
            };
            let (hits, _) = tiered_match(
                b,
                rows,
                candidates.get(&key).map_or(&[], Vec::as_slice),
                &policy,
            );
            for i in hits {
                state[i] = 1
            }
        }
    }
    for exact_only in [true, false] {
        for (b, key, hits) in &mut selected {
            if !hits.is_empty() {
                continue;
            }
            let policy = Policy {
                state: &state,
                single: true,
                exact_only,
                ..Default::default()
            };
            *hits = tiered_match(
                b,
                rows,
                candidates.get(key).map_or(&[], Vec::as_slice),
                &policy,
            )
            .0;
            for &i in hits.iter() {
                if state[i] == 2 {
                    continue;
                }
                state[i] = 2;
                let row = totals.entry(key.clone()).or_default();
                row.rw_frames += rows[i].frames;
                row.rw_bbox += rows[i].bbox;
                row.rw_time += rows[i].work_time;
            }
        }
    }
    for (b, key, hits) in selected {
        let rws: Vec<_> = hits.iter().map(|&i| &rows[i]).collect();
        let policy = Policy {
            alt: rws
                .iter()
                .map(|r| r.job_id.as_str())
                .filter(|s| !s.is_empty())
                .collect(),
            ..Default::default()
        };
        let ids = by_task.get(&key.1).map_or(&[][..], Vec::as_slice);
        let workers: HashSet<_> = rws
            .iter()
            .map(|r| r.worker_key.as_str())
            .filter(|s| !s.is_empty())
            .collect();
        let mut matched = (vec![], 0);
        if !workers.is_empty() {
            let subset: Vec<_> = ids
                .iter()
                .copied()
                .filter(|&i| workers.contains(blocks[i].annotator_key.as_str()))
                .collect();
            matched = tiered_match(b, blocks, &subset, &policy);
        }
        if matched.0.is_empty() {
            matched = tiered_match(b, blocks, ids, &policy)
        }
        let anns: Vec<_> = matched.0.iter().map(|&i| &blocks[i]).collect();
        if let Some(d) = compare(b, &rws, &anns, matched.1, &idx) {
            if let Some(row) = totals.get_mut(&key) {
                row.daily_diffs.push(d)
            }
        }
    }
    for (i, r) in rows.iter().enumerate() {
        if state[i] == 2
            || !included(&r.task)
            || (r.frames == 0. && r.bbox == 0. && r.work_time == 0.)
        {
            continue;
        }
        let Some(dt) = r.date().filter(|d| period.contains(d)) else {
            continue;
        };
        let key = r.reviewer_key();
        let Some(row) = totals.get_mut(&key) else {
            continue;
        };
        if by_reviewer.get(&key).is_some_and(|list| {
            list.iter().any(|b| match r.range() {
                Some(span) => {
                    b.range().is_some_and(|x| overlap(span, x)) && compatible(&r.job_id, &b.job_id)
                }
                None => !r.job_id.is_empty() && r.job_id == b.job_id,
            })
        }) {
            continue;
        }
        row.daily_diffs.push(ReviewerDiffRecord {
            date: dt,
            rw_date: Some(dt),
            inspector: display_annotator_name(&key.0),
            inspector_key: key.0,
            annotator: r.worker_display.clone(),
            task: key.1,
            job_id: r.job_id.clone(),
            rw_range: fmt_range(r.start_frame, r.end_frame),
            rw_frames: r.frames,
            rw_bbox: r.bbox,
            rw_rows: locs(&[r]),
            reason: "Có bên Review nhưng chưa ghi Work Log Inspector".into(),
            kind: "pending_rework".into(),
            ..Default::default()
        })
    }
    for ((k, t), mut row) in totals {
        if [
            row.wl_frames,
            row.wl_bbox,
            row.wl_time,
            row.rw_frames,
            row.rw_bbox,
            row.rw_time,
        ]
        .iter()
        .all(|&v| v == 0.)
        {
            continue;
        }
        row.inspector = display_annotator_name(&k);
        row.inspector_key = k;
        row.task = t;
        row.daily_diffs.sort_by_key(|d| d.date);
        report.reviewer_audit_rows.push(row);
    }
    report
        .reviewer_audit_rows
        .sort_by(|a, b| (&a.task, &a.inspector).cmp(&(&b.task, &b.inspector)));
    report.reviewer_daily_diffs = report
        .reviewer_audit_rows
        .iter()
        .flat_map(|r| r.daily_diffs.iter().cloned())
        .collect();
    report.reviewer_daily_diffs.sort_by_key(|d| {
        (
            d.kind != "mismatch",
            d.inspector.to_uppercase(),
            d.date,
            d.task.clone(),
        )
    });
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn corrected_id_and_conflicting_overlap() {
        let inspector = Block {
            job_name: "sample".into(),
            job_id: "7".into(),
            start_frame: Some(10),
            end_frame: Some(19),
            frames: 10.,
            bbox: 9,
            ..Default::default()
        };
        let mut worker = inspector.clone();
        worker.job_id = "8".into();
        worker.job_name = "correct".into();
        let check =
            |w: &Block, p: &Policy| tiered_match(&inspector, std::slice::from_ref(w), &[0], p).1;
        assert_eq!(check(&worker, &Policy::default()), 2);
        worker.bbox = 0;
        assert_eq!(check(&worker, &Policy::default()), 0);
        assert_eq!(
            check(
                &worker,
                &Policy {
                    alt: HashSet::from(["8"]),
                    ..Default::default()
                }
            ),
            1
        );
        worker.job_name = "sample".into();
        worker.end_frame = Some(16);
        assert_eq!(check(&worker, &Policy::default()), 0);
        worker.job_id.clear();
        assert_eq!(check(&worker, &Policy::default()), 5);
    }
}
