use super::*;
use crate::xml_xlsx::{Extras, Rect};
pub fn parse_dist_assignees(s: &str) -> Vec<String> {
    let mut keys = vec![];
    for token in HINT
        .replace_all(s, " ")
        .split(['/', ',', ';', '+', '&', '\n'])
    {
        let key = person_key(token);
        if !key.is_empty() && !keys.contains(&key) {
            keys.push(key)
        }
    }
    keys
}
fn append(raw: &mut String, keys: &mut Vec<String>, s: &str) {
    for k in parse_dist_assignees(s) {
        if !keys.contains(&k) {
            keys.push(k)
        }
    }
    if !s.is_empty() && !raw.contains(s) {
        if !raw.is_empty() {
            raw.push_str("; ")
        }
        raw.push_str(s)
    }
}
fn grid(g: &Grid, x: &Extras) -> Vec<Vec<String>> {
    let mut h = size(g).0;
    for r in x.merges.iter().chain(x.links.iter().map(|v| &v.0)) {
        h = h.max(r.bottom + 1)
    }
    let mut rows: Vec<Vec<_>> = (0..h)
        .map(|r| (0..20).map(|c| text(cell(g, r, c))).collect())
        .collect();
    let mut inner = std::collections::HashSet::new();
    let coords = |a: Rect| {
        (a.top..=a.bottom).flat_map(move |r| (a.left..=a.right.min(19)).map(move |c| (r, c)))
    };
    for &a in &x.merges {
        inner.extend(coords(a).skip(1));
    }
    for (a, link) in &x.links {
        for (r, c) in coords(*a) {
            if rows[r][c].is_empty() && !inner.contains(&(r, c)) {
                rows[r][c] = link.clone()
            }
        }
    }
    for &a in &x.merges {
        if a.left >= 20 || a.top > a.bottom {
            continue;
        }
        let value = rows[a.top][a.left].clone();
        for (r, c) in coords(a).skip(1) {
            if rows[r][c].is_empty() {
                rows[r][c] = value.clone()
            }
        }
    }
    rows
}
pub fn parse_distribution(path: &Path) -> Result<Vec<DistributionJobRecord>> {
    static FR: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"(\d+)\s*[-~–—]\s*(\d+)").unwrap());
    static TAIL: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"/(\d+)$").unwrap());
    let mut result = vec![];
    visit(
        path,
        xml_xlsx::Source::Distribution,
        |_| false,
        |sheet, g, x| {
            let grid = grid(g, x);
            let Some((hdr, task, url, frame, name, ins)) =
                grid.iter().take(20).enumerate().find_map(|(r, row)| {
                    let h: Vec<_> = row
                        .iter()
                        .map(|s| {
                            s.to_uppercase()
                                .split_whitespace()
                                .collect::<Vec<_>>()
                                .join(" ")
                        })
                        .collect();
                    let url = h.iter().position(|s| {
                        s == "URL"
                            || s.contains("JOB URL")
                            || s.contains("JOB_URL")
                            || s.contains("JOB(URL)")
                    })?;
                    let fr = h
                        .iter()
                        .position(|s| s == "FRAME" || s == "FRAMES" || s.contains("FRAME RANGE"))?;
                    let tk = h
                        .iter()
                        .position(|s| {
                            s == "TASK"
                                || s.contains("TASK NAME")
                                || s.contains("TASK_NAME")
                                || s.contains("JOB NAME")
                        })
                        .unwrap_or(url.saturating_sub(1));
                    let nm = h
                        .iter()
                        .enumerate()
                        .position(|(i, s)| {
                            ![tk, url, fr].contains(&i)
                                && (s.contains("ANNOTATOR")
                                    || s.contains("WORKER")
                                    || s.contains("ASSIGNEE")
                                    || (s.contains("NAME")
                                        && !s.contains("TASK")
                                        && !s.contains("JOB")
                                        && !s.contains("FILE")))
                        })
                        .unwrap_or(fr + 1);
                    let ins = h.iter().enumerate().position(|(i, s)| {
                        i > nm
                            && (s.contains("INSP") || s.contains("INPECT") || s.contains("REVIEW"))
                    });
                    Some((r, tk, url, fr, nm, ins))
                })
            else {
                return;
            };
            let mut jobs = IndexMap::new();
            for (i, row) in grid.iter().enumerate().skip(hdr + 1) {
                let link = &row[url];
                let mut job_id = extract_id(link, "/jobs/");
                if job_id.is_empty() {
                    if let Some(m) = TAIL.captures(link) {
                        job_id = m[1].into()
                    } else {
                        continue;
                    }
                }
                let Some(m) = FR.captures(&row[frame]) else {
                    continue;
                };
                let (Ok(a), Ok(b)) = (m[1].parse::<i64>(), m[2].parse::<i64>()) else {
                    continue;
                };
                let (sf, ef) = (a.min(b), a.max(b));
                let key = normalize_job_name(&row[task]);
                let rec = jobs
                    .entry((key.clone(), job_id.clone(), sf, ef))
                    .or_insert_with(|| DistributionJobRecord {
                        sheet_name: sheet.into(),
                        row_num: i + 1,
                        task_name: row[task].clone(),
                        task_name_key: key,
                        job_url: link.clone(),
                        job_id,
                        start_frame: sf,
                        end_frame: ef,
                        cvat_task_id: extract_id(link, "/tasks/"),
                        ..Default::default()
                    });
                if let Some(n) = row.get(name) {
                    append(&mut rec.assignee_raw, &mut rec.assignee_keys, n)
                }
                if let Some(j) = ins {
                    append(&mut rec.reviewer_raw, &mut rec.reviewer_keys, &row[j])
                }
            }
            result.extend(jobs.into_values());
        },
    )?;
    Ok(result)
}
