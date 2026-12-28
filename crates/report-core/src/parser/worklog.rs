use super::*;
use chrono::Datelike;
fn month(v: &Data) -> Option<u32> {
    Some(match v.get_string()?.trim().to_ascii_lowercase().as_str() {
        "january" | "jan" => 1,
        "february" | "feb" => 2,
        "march" | "mar" => 3,
        "april" | "apr" => 4,
        "may" => 5,
        "june" | "jun" => 6,
        "july" | "jul" => 7,
        "august" | "aug" => 8,
        "september" | "sep" | "sept" => 9,
        "october" | "oct" => 10,
        "november" | "nov" => 11,
        "december" | "dec" => 12,
        _ => return None,
    })
}
fn majority(dates: &[Option<NaiveDate>]) -> Option<i32> {
    let mut counts = IndexMap::new();
    for d in dates.iter().flatten() {
        *counts.entry(d.year()).or_insert(0i32) += 1
    }
    counts.into_iter().min_by_key(|(_, v)| -v).map(|(k, _)| k)
}
fn resolve_col_dates(g: &Grid, m: Option<usize>, r: usize) -> Vec<(usize, NaiveDate)> {
    let n = size(g).1;
    if n <= 8 {
        return vec![];
    }
    let dates: Vec<_> = (0..n).map(|c| date(cell(g, r, c))).collect();
    let mut starts: Vec<_> = (8..n)
        .filter_map(|c| Some((c, month(cell(g, m?, c))?)))
        .collect();
    if starts.is_empty() {
        return dates
            .into_iter()
            .enumerate()
            .skip(8)
            .filter_map(|(i, d)| Some((i, d?)))
            .collect();
    }
    let fallback = majority(&dates[8..]).unwrap_or_else(|| chrono::Local::now().year());
    if starts[0].0 > 8 {
        starts.insert(0, (8, 0))
    }
    starts.push((n, 0));
    let mut out = vec![];
    for pair in starts.windows(2) {
        let (start, mon) = pair[0];
        let end = pair[1].0;
        let year = majority(&dates[start..end]).unwrap_or(fallback);
        for (c, &d) in dates.iter().enumerate().take(end).skip(start) {
            let corrected = if mon == 0 {
                d
            } else {
                NaiveDate::from_ymd_opt(
                    year,
                    mon,
                    d.map_or_else(|| num(cell(g, r, c)) as u32, |v| v.day()),
                )
            };
            if let Some(dt) = corrected {
                out.push((c, dt))
            }
        }
    }
    out
}
pub fn parse_worklog(path: &Path) -> Result<LoadedDataset> {
    let mut ds = LoadedDataset::default();
    visit(
        path,
        xml_xlsx::Source::Worklog,
        |s| {
            SKIP_NON_DATA_WORKLOG_SHEETS.contains(&s)
                || INACTIVE_ANNOTATOR_KEYS.contains(&normalize_annotator_key(s).as_str())
        },
        |s, g, x| {
            let (h, w) = size(g);
            if h < 5 {
                return;
            }
            let top = 0..h.min(45);
            let m = top
                .clone()
                .find(|&r| (0..w).any(|c| month(cell(g, r, c)).is_some()));
            let Some(dr) = top
                .clone()
                .find(|&r| text(cell(g, r, 4)).eq_ignore_ascii_case("job"))
                .or_else(|| {
                    top.clone()
                        .find(|&r| (8..w).filter(|&c| date(cell(g, r, c)).is_some()).count() >= 10)
                })
            else {
                return;
            };
            let dates = resolve_col_dates(g, m, dr);
            let key = normalize_annotator_key(s);
            let display = display_annotator_name(s);
            let reviewer = FIRST_REVIEWER_KEYS.contains(&key.as_str());
            let (daily, blocks, notes) = if reviewer {
                (
                    &mut ds.reviewer_worklog_daily,
                    &mut ds.reviewer_worklog_blocks,
                    &mut ds.reviewer_worklog_notes,
                )
            } else {
                (
                    &mut ds.worklog_daily,
                    &mut ds.worklog_blocks,
                    &mut ds.worklog_notes,
                )
            };
            let mut agg = IndexMap::new();
            let mut mh = false;
            for r in 0..h {
                let job_name = text(cell(g, r, 4));
                let task = text(cell(g, r, if r < dr { 6 } else { 1 })).to_uppercase();
                if r < dr {
                    if job_name.eq_ignore_ascii_case("MH") {
                        mh = true
                    } else if job_name.to_uppercase().contains("FRAME/HOUR") || task == "TOTAL_TIME"
                    {
                        mh = false
                    }
                    if !mh || task.is_empty() {
                        continue;
                    }
                } else if r == dr
                    || task.is_empty()
                    || SUBROW_KEYWORDS.iter().any(|k| task.contains(k))
                    || (!reviewer && task.ends_with("_REW"))
                {
                    continue;
                }
                let job_id = int(cell(g, r, 5))
                    .map(|v| v.to_string())
                    .unwrap_or_default();
                let (mut sr, mut er) = (None, None);
                for j in r + 1..(r + 4).min(h) {
                    let sub = text(cell(g, j, 1)).to_uppercase();
                    if sub.contains("START") {
                        sr = Some(j)
                    } else if sub.contains("END") {
                        er = Some(j)
                    }
                }
                for &(c, date) in &dates {
                    let frames = num(cell(g, r, c));
                    if frames <= 0. {
                        continue;
                    }
                    let rec =
                        agg.entry((date, task.clone()))
                            .or_insert_with(|| WorklogDailyRecord {
                                annotator_key: key.clone(),
                                annotator_display: display.clone(),
                                sheet_name: s.into(),
                                date,
                                task: task.clone(),
                                ..Default::default()
                            });
                    if r < dr {
                        rec.work_time += frames;
                        continue;
                    }
                    let cell_ref = format!(
                        "{}{}",
                        rust_xlsxwriter::column_number_to_name(c as u16),
                        r + 1
                    );
                    rec.frames += frames;
                    rec.cell_refs.push(cell_ref.clone());
                    let mut bbox = 0;
                    if let Some(raw) = x.comments.get(&cell_ref) {
                        let (parsed_bbox, _) = parse_box_from_note(raw);
                        bbox = parsed_bbox.unwrap_or_default();
                        rec.bbox += bbox;
                        notes.push(WorklogNoteRecord {
                            annotator_key: key.clone(),
                            annotator_display: display.clone(),
                            sheet_name: s.into(),
                            date,
                            task: task.clone(),
                            cell_ref: cell_ref.clone(),
                            frames_in_cell: frames,
                            parsed_bbox,
                            raw_note: raw.clone(),
                        });
                    }
                    blocks.push(WorklogBlockRecord {
                        annotator_key: key.clone(),
                        annotator_display: display.clone(),
                        sheet_name: s.into(),
                        date,
                        task: task.clone(),
                        job_id: job_id.clone(),
                        start_frame: sr.and_then(|j| int(cell(g, j, c))),
                        end_frame: er.and_then(|j| int(cell(g, j, c))),
                        frames,
                        bbox,
                        cell_ref,
                        job_name: job_name.clone(),
                    });
                }
            }
            daily.extend(agg.into_values());
        },
    )?;
    Ok(ds)
}
