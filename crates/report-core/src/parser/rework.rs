use super::*;
pub fn parse_rework(path: &Path) -> Result<Vec<ReworkRecord>> {
    let mut rows = vec![];
    visit(
        path,
        xml_xlsx::Source::Rework,
        |s| s.starts_with("EXAMPLE") || SKIP_REWORK_SHEETS.contains(&s),
        |sheet, g, x| {
            let cols = header(g, 0, 26);
            let find = |names: &[&str], parts: &[&str], default: usize, exclude: &[&str]| {
                names
                    .iter()
                    .find_map(|&n| cols.iter().position(|c| c == n))
                    .or_else(|| {
                        parts.iter().find_map(|&p| {
                            cols.iter().position(|c| {
                                c.contains(p) && !exclude.iter().any(|e| c.contains(e))
                            })
                        })
                    })
                    .unwrap_or(default)
            };
            let simple = |name: &str, i| find(&[name], &[name], i, &[]);
            let a = find(&["DATE"], &["DATE"], 0, &["REWORK", "SECONDARY"]);
            let task = simple("TASK", 1);
            let url = find(&["JOB(URL)", "JOB (URL)"], &["JOB", "URL"], 2, &[]);
            let start = find(&["WORKING FRAME START"], &["FRAME START"], 4, &[]);
            let end = find(&["WORKING FRAME END"], &["FRAME END"], 5, &[]);
            let insp = simple("INSPECTOR", 7);
            let worker = simple("WORKER", 8);
            let img = find(&["#IMAGE", "IMAGE"], &["#IMAGE", "IMAGE"], 14, &[]);
            let time = simple("WORKING TIME", 15);
            let e1 = find(&["ISSUE FRAME"], &["ISSUE FRAME"], 16, &["NUMBER"]);
            let b1 = simple("ISSUE BBOX", 17);
            let e2 = find(&["PANGYO FEEDBACK FRAME"], &["FEEDBACK FRAME"], 18, &[]);
            let b2 = find(&["PANGYO FEEDBACK BBOX"], &["FEEDBACK BBOX"], 19, &[]);
            let v = find(
                &["DATE OF SECONDARY REVIEW"],
                &["SECONDARY REVIEW"],
                21,
                &["REVIEWER"],
            );
            let mut notes = HashMap::<usize, Vec<String>>::new();
            for (addr, n) in &x.comments {
                if let Ok(i) = addr
                    .trim_start_matches(|c: char| c.is_ascii_uppercase())
                    .parse()
                {
                    notes.entry(i).or_default().push(format!("{addr}: {n}"));
                }
            }
            let h = size(g).0;
            let sub =
                |i| i < h && int(cell(g, i, start)).is_none() && int(cell(g, i, end)).is_none();
            for r in 1..h {
                let c = |i| cell(g, r, i);
                let (Some(sf), Some(ef)) = (int(c(start)), int(c(end))) else {
                    continue;
                };
                let raw = text(c(worker));
                let key = normalize_annotator_key(&raw);
                if raw.is_empty() || INACTIVE_ANNOTATOR_KEYS.contains(&key.as_str()) {
                    continue;
                }
                let mut task_name = text(c(task));
                let mut block = vec![];
                for j in r..h {
                    if j != r && !sub(j) {
                        break;
                    }
                    if task_name.is_empty() {
                        task_name = text(cell(g, j, task))
                    }
                    if let Some(lines) = notes.get(&(j + 1)) {
                        block.extend(lines.iter().cloned())
                    }
                }
                let job_url = text(c(url));
                rows.push(ReworkRecord {
                    sheet_name: sheet.into(),
                    row_num: r + 1,
                    date_inspect: date(c(a)),
                    date_work: date(c(v)),
                    task: normalize_task(&task_name),
                    worker_key: key,
                    worker_display: display_annotator_name(&raw),
                    inspector: text(c(insp)),
                    job_id: extract_id(&job_url, "/jobs/"),
                    job_url,
                    frames: num(c(img)),
                    bbox: if sub(r + 1) {
                        num(cell(g, r + 1, img))
                    } else {
                        0.
                    },
                    err_first: num(c(e1)),
                    err_first_bbox: num(c(b1)),
                    err_second: num(c(e2)),
                    err_second_bbox: num(c(b2)),
                    work_time: num(c(time)),
                    notes: block.join(" | "),
                    start_frame: Some(sf),
                    end_frame: Some(ef),
                });
            }
        },
    )?;
    Ok(rows)
}
pub fn resolve_missing_rework_tasks(rows: &mut [ReworkRecord], blocks: &[WorklogBlockRecord]) {
    if rows.iter().all(|r| !r.task.is_empty()) {
        return;
    }
    let mut counts = HashMap::<String, IndexMap<String, i32>>::new();
    for (job, task) in rows
        .iter()
        .map(|r| (&r.job_id, &r.task))
        .chain(blocks.iter().map(|b| (&b.job_id, &b.task)))
    {
        if !job.is_empty() && !task.is_empty() {
            *counts
                .entry(job.clone())
                .or_default()
                .entry(task.clone())
                .or_default() += 1
        }
    }
    for r in rows.iter_mut().filter(|r| r.task.is_empty()) {
        let best = blocks
            .iter()
            .filter(|b| !b.task.is_empty() && b.annotator_key == r.worker_key)
            .filter_map(|b| {
                let range = r.start_frame.is_some()
                    && r.end_frame.is_some()
                    && b.start_frame == r.start_frame
                    && b.end_frame == r.end_frame;
                let fr = (b.frames - r.frames).abs() < 1e-6 && r.frames > 0.;
                let bb = (b.bbox as f64 - r.bbox).abs() < 1e-6 && r.bbox > 0.;
                let job = !r.job_id.is_empty() && b.job_id == r.job_id;
                let gap = r
                    .date_work
                    .or(r.date_inspect)
                    .map_or(999, |dt| (dt - b.date).num_days().abs());
                let tier = if range && fr && (bb || b.bbox == 0 || r.bbox == 0.) {
                    0
                } else if range {
                    1
                } else if job && fr {
                    2
                } else if fr && bb && gap <= 14 {
                    3
                } else {
                    return None;
                };
                Some(((tier, !job, !bb, !fr, gap), &b.task))
            })
            .min_by_key(|(score, _)| *score)
            .map(|(_, v)| v);
        r.task = best
            .or_else(|| {
                counts
                    .get(&r.job_id)?
                    .iter()
                    .min_by_key(|(_, v)| -**v)
                    .map(|(k, _)| k)
            })
            .cloned()
            .unwrap_or_else(|| "UNKNOWN".into());
    }
}
