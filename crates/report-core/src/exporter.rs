use crate::{models::*, report::ranking, Result};
use rust_xlsxwriter::{Format, FormatAlign, FormatBorder, Formula, Workbook, Worksheet, XlsxError};
use std::{collections::BTreeSet, path::Path};
type X = std::result::Result<(), XlsxError>;
const DARK: u32 = 0x333333;
const WARN: u32 = 0xFFF2CC;
const INFO: u32 = 0xDDEBF7;
const OK: u32 = 0xE2EFDA;
const ZEBRA: u32 = 0xF8F9FA;
pub const SHEETS: [&str; 5] = [
    "Task",
    "Annotator",
    "Inspector",
    "Xep_Hang",
    "Audit_&_Notes",
];
fn cell() -> Format {
    Format::new()
        .set_font_name("Times New Roman")
        .set_font_size(10)
        .set_align(FormatAlign::VerticalCenter)
        .set_align(FormatAlign::Center)
        .set_border(FormatBorder::Thin)
        .set_border_color(0xBFBFBF)
}
fn ui() -> Format {
    cell().set_font_name("Segoe UI").set_text_wrap()
}
fn dark() -> Format {
    cell()
        .set_bold()
        .set_background_color(DARK)
        .set_font_color(0xFFFFFF)
        .set_border_color(0x000000)
        .set_text_wrap()
}
fn num() -> Format {
    cell().set_align(FormatAlign::Right).set_num_format("0")
}
fn decimal() -> Format {
    num().set_num_format("0.00").set_bold()
}
fn period(r: &ReportResult) -> String {
    format!(
        "{} ~ {}",
        r.start_date.format("%Y.%m.%d"),
        r.end_date.format("%Y.%m.%d")
    )
}
fn title(s: &mut Worksheet, r: u32, n: u16, t: &str) -> X {
    let f = if r == 0 && s.name() != "Xep_Hang" && s.name() != "Audit_&_Notes" {
        dark().set_font_size(12)
    } else {
        dark().set_font_name("Segoe UI")
    };
    s.merge_range(r, 0, r, n - 1, t, &f)?;
    s.set_row_height(r, if t.len() > 85 { 40 } else { 24 })?;
    Ok(())
}
fn widths(s: &mut Worksheet, ws: &[u16]) -> X {
    for (i, &w) in ws.iter().enumerate() {
        s.set_column_width(i as u16, w)?;
    }
    Ok(())
}
fn header(s: &mut Worksheet, r: u32, h: &[&str]) -> X {
    let mut f = dark()
        .set_background_color(0x444444)
        .set_border_bottom(FormatBorder::Medium);
    if s.name() == "Audit_&_Notes" {
        f = f.set_font_name("Segoe UI")
    }
    s.set_row_height(
        r,
        if h.iter().any(|v| v.lines().count() >= 3) {
            60
        } else {
            30
        },
    )?;
    for (c, &v) in h.iter().enumerate() {
        s.write_string_with_format(r, c as u16, v, &f)?;
    }
    Ok(())
}
fn group(s: &mut Worksheet, a: u32, z: u32, c: u16, t: &str, f: &Format) -> X {
    let f = f
        .clone()
        .set_border_top(FormatBorder::Medium)
        .set_border_bottom(FormatBorder::Medium);
    if z > a {
        s.merge_range(a, c, z, c, t, &f)?;
    } else {
        s.write_string_with_format(a, c, t, &f)?;
    }
    Ok(())
}
fn formula(s: &mut Worksheet, r: u32, c: u16, expr: String, f: &Format) -> X {
    s.write_formula_with_format(r, c, Formula::new(expr), f)?;
    Ok(())
}
fn metrics(s: &mut Worksheet, r: u32, c: u16, values: &[f64], warning: bool) -> X {
    for (i, &v) in values.iter().enumerate() {
        let mut fmt = if i == 2 {
            num().set_num_format("0.##")
        } else {
            num()
        };
        if warning && i < 2 {
            fmt = fmt.set_background_color(WARN)
        }
        s.write_number_with_format(r, c + i as u16, v, &fmt)?;
    }
    Ok(())
}
fn mismatch(a: &AggregatedRow) -> bool {
    a.daily_diffs.iter().any(|d| d.kind == "mismatch")
}
fn task(s: &mut Worksheet, report: &ReportResult, highlight: bool) -> X {
    title(s, 0, 18, &period(report))?;
    header(s, 1, TASK_HEADERS)?;
    widths(
        s,
        &[
            11, 13, 12, 12, 11, 11, 11, 11, 11, 13, 13, 13, 13, 11, 13, 13, 13, 13,
        ],
    )?;
    s.set_freeze_panes(2, 2)?;
    let mut start = 2;
    for g in &report.task_groups {
        if g.rows.is_empty() {
            continue;
        }
        let end = start + g.rows.len() as u32 - 1;
        for c in [0, 13] {
            group(s, start, end, c, &g.task, &dark())?
        }
        for (i, row) in g.rows.iter().enumerate() {
            let r = start + i as u32;
            let n = r + 1;
            let warn = highlight && mismatch(row);
            s.write_string_with_format(
                r,
                1,
                &row.annotator,
                &if warn {
                    cell().set_background_color(WARN)
                } else {
                    cell()
                },
            )?;
            metrics(
                s,
                r,
                2,
                &[
                    row.work_load,
                    row.work_bbox,
                    row.work_time,
                    row.err_first_bbox,
                    row.err_second_bbox,
                    row.err_first,
                    row.err_second,
                ],
                warn,
            )?;
            for (j, expr) in [
                format!("=IF(E{n}>0,C{n}/E{n},0)"),
                format!("=IF(E{n}>0,D{n}/E{n},0)"),
                format!("=IF(D{n}>0,(F{n}+G{n})/D{n}*100,0)"),
                format!("=IF(C{n}>0,(H{n}+I{n})/C{n}*100,0)"),
            ]
            .into_iter()
            .enumerate()
            {
                formula(
                    s,
                    r,
                    9 + j as u16,
                    expr,
                    &if j < 2 {
                        decimal()
                    } else {
                        decimal().set_font_color(0xC00000)
                    },
                )?;
            }
        }
        summary(s, start, end, false)?;
        start = end + 1;
    }
    Ok(())
}
fn summary(s: &mut Worksheet, start: u32, end: u32, inspector: bool) -> X {
    let sum = |c| format!("SUM({c}{}:{c}{})", start + 1, end + 1);
    let (c, d, e, f, g, h, i) = (
        sum('C'),
        sum('D'),
        sum('E'),
        sum('F'),
        sum('G'),
        sum('H'),
        sum('I'),
    );
    let mut expressions = vec![
        format!("=IF({e}>0,{c}/{e},0)"),
        format!("=IF({e}>0,{d}/{e},0)"),
    ];
    if inspector {
        expressions.push(format!("=IF({c}>0,{g}/{c}*100,0)"));
        expressions.push(format!("=IF(({f}+{g})>0,{f}/({f}+{g}),1)"));
    } else {
        expressions.push(format!("=IF({d}>0,({f}+{g})/{d}*100,0)"));
        expressions.push(format!("=IF({c}>0,({h}+{i})/{c}*100,0)"));
    }
    for (j, expr) in expressions.into_iter().enumerate() {
        let col = if inspector { 7 } else { 14 } + j as u16;
        let mut fmt = decimal()
            .set_background_color(ZEBRA)
            .set_border_top(FormatBorder::Medium)
            .set_border_bottom(FormatBorder::Medium);
        if j >= 2 {
            fmt = fmt.set_font_color(0xC00000)
        }
        if inspector && j == 3 {
            fmt = fmt.set_num_format("0.00%").set_font_color(0x375623)
        }
        group(s, start, end, col, "", &fmt)?;
        formula(s, start, col, expr, &fmt)?;
    }
    Ok(())
}
fn annotator(s: &mut Worksheet, report: &ReportResult, highlight: bool) -> X {
    title(s, 0, 11, &period(report))?;
    header(s, 1, ANN_HEADERS)?;
    widths(s, &[15, 11, 12, 11, 14, 14, 13, 13, 14, 14, 14])?;
    s.set_freeze_panes(2, 1)?;
    for (i, row) in report.annotator_rows.iter().enumerate() {
        let r = i as u32 + 2;
        let n = r + 1;
        let warn = highlight && mismatch(row);
        s.write_string_with_format(
            r,
            0,
            &row.annotator,
            &if warn {
                cell().set_background_color(WARN)
            } else {
                cell()
            },
        )?;
        metrics(
            s,
            r,
            1,
            &[
                row.work_load,
                row.work_bbox,
                row.work_time,
                row.err_first,
                row.err_second,
            ],
            warn,
        )?;
        for (j, expr) in [
            format!("=IF(D{n}>0,B{n}/D{n},0)"),
            format!("=IF(D{n}>0,C{n}/D{n},0)"),
            format!("=IF(B{n}>0,E{n}/B{n}*100,0)"),
            format!("=IF(B{n}>0,F{n}/B{n}*100,0)"),
            format!("=IF(B{n}>0,(E{n}+F{n})/B{n}*100,0)"),
        ]
        .into_iter()
        .enumerate()
        {
            formula(
                s,
                r,
                6 + j as u16,
                expr,
                &if j < 2 {
                    decimal()
                } else {
                    decimal().set_font_color(0xC00000)
                },
            )?;
        }
    }
    Ok(())
}
fn inspector(s: &mut Worksheet, report: &ReportResult) -> X {
    title(s, 0, 11, &period(report))?;
    header(s, 1, INSP_HEADERS)?;
    widths(s, &[13, 13, 12, 12, 11, 13, 13, 13, 13, 13, 14])?;
    s.set_freeze_panes(2, 2)?;
    let mut start = 2;
    for g in &report.inspector_groups {
        if g.rows.is_empty() {
            continue;
        }
        let end = start + g.rows.len() as u32 - 1;
        group(s, start, end, 0, &g.inspector, &dark())?;
        for (i, row) in g.rows.iter().enumerate() {
            let r = start + i as u32;
            s.write_string_with_format(r, 1, &row.annotator, &cell())?;
            metrics(
                s,
                r,
                2,
                &[
                    row.work_load,
                    row.work_bbox,
                    row.work_time,
                    row.err_first,
                    row.err_second,
                ],
                false,
            )?;
        }
        summary(s, start, end, true)?;
        start = end + 1;
    }
    if start > 2 {
        s.write_string_with_format(start, 0, "TOTAL", &dark())?;
        for (i, c) in ['C', 'D', 'E', 'F', 'G'].into_iter().enumerate() {
            formula(
                s,
                start,
                2 + i as u16,
                format!("=SUM({c}3:{c}{start})"),
                &num()
                    .set_bold()
                    .set_num_format(if c == 'E' { "0.00" } else { "#,##0" }),
            )?;
        }
    }
    Ok(())
}
const TASK_HEADERS: &[&str] = &[
    "TASK",
    "Annotator",
    "Work Load",
    "Work BBOX",
    "Work Time",
    "1st Err\n(BBOX)",
    "2nd Err\n(BBOX)",
    "1st Err\n(Frame)",
    "2nd Err\n(Frame)",
    "FRAME Per\nHour",
    "BBOX Per\nHour",
    "Err Rate\nBBOX (%)",
    "Err Rate\nFrame (%)",
    "TASK",
    "Avg\nFrame/h",
    "Avg\nBBOX/h",
    "Err Rate\nBBOX (%)",
    "Err Rate\nFrame (%)",
];
const ANN_HEADERS: &[&str] = &[
    "Annotator",
    "Work\nLoad",
    "Work\nBBOX",
    "Work Time",
    "First\nInspection\nError (By\nFrame)",
    "Second\nInspection\nError (By\nFrame)",
    "FRAME Per\nHour",
    "BBOX Per\nHour",
    "First\nInspection\nError Rate\n(By Frame)",
    "Second\nInspection\nError Rate\n(By Frame)",
    "Total Error\nRate (By\nFrame)",
];
const INSP_HEADERS: &[&str] = &[
    "INSPECTOR",
    "Annotator",
    "Work Load",
    "Work BBOX",
    "Work Time",
    "First\nInspection\nError (By\nFrame)",
    "Second\nInspection\nError (By\nFrame)",
    "FRAME Per\nHour",
    "BBOX Per\nHour",
    "Error Rate\nFrame (%)",
    "First\nInspector\nRecall (By\nFrame)",
];
const AUDIT_HEADERS: &[&str] = &[
    "TASK",
    "Annotator",
    "Work Log (Frame)",
    "Review (Frame)",
    "Lệch Frame",
    "Work Log (BBOX)",
    "Review (BBOX)",
    "Lệch BBOX",
    "Số Note",
    "Trạng thái",
    "Chi tiết ngày",
];
const DIFF_HEADERS: &[&str] = &[
    "Loại",
    "Annotator",
    "Ngày Work Log",
    "Ngày Review",
    "TASK",
    "Frame Start ~ End",
    "Work Log (Frame)",
    "Review (Frame)",
    "Lệch Frame",
    "Work Log (BBOX)",
    "Review (BBOX)",
    "Lệch BBOX",
    "Ghi chú / Nguyên nhân",
];
const NOTE_HEADERS: &[&str] = &[
    "Annotator",
    "Ngày",
    "TASK",
    "Work Log (Frame)",
    "Work Log (BBOX)",
    "Nội dung Note gốc",
];

fn ranks(s: &mut Worksheet, report: &ReportResult) -> X {
    widths(s, &[10, 22, 18, 16, 18, 14])?;
    let mut r = 0;
    let dates = period(report);
    for perf in [false, true] {
        for insp in [false, true] {
            let role = if insp { "INSPECTOR" } else { "ANNOTATOR" };
            let name = if insp {
                "Inspector (Lần 1)"
            } else {
                "Annotator (Worker)"
            };
            let caption = if perf {
                format!("HIỆU SUẤT {role} — TỈ LỆ LỖI THẤP & SẢN LƯỢNG CAO ({dates})")
            } else if insp {
                format!("BẢNG XẾP HẠNG INSPECTOR (LẦN 1) — {dates}\nTỉ lệ lỗi Frame thấp nhất theo Annotator đang chọn")
            } else {
                format!("BẢNG XẾP HẠNG ANNOTATOR (WORKER) — TỈ LỆ LỖI FRAME THẤP NHẤT ({dates})")
            };
            title(s, r, if perf { 6 } else { 3 }, &caption)?;
            let mut headers = vec!["Hạng", name];
            if perf {
                headers.extend(["Work Load (Frame)", "Work BBOX"])
            }
            headers.push("Err Rate Frame (%)");
            if perf {
                headers.push("Điểm Tổng")
            }
            header(s, r + 1, &headers)?;
            r += 2;
            for (i, row) in ranking(report, insp, perf).iter().enumerate() {
                let f = if i < 3 {
                    cell().set_background_color(OK)
                } else {
                    cell()
                };
                let bold = f.clone().set_bold();
                s.write_number_with_format(r, 0, (i + 1) as f64, &bold)?;
                s.write_string_with_format(r, 1, row.name, &bold)?;
                s.write_number_with_format(
                    r,
                    if perf { 4 } else { 2 },
                    (row.error * 100.).round_ties_even() / 100.,
                    &bold
                        .clone()
                        .set_num_format("0.00")
                        .set_font_color(if i < 3 { 0x375623 } else { 0xC00000 }),
                )?;
                if perf {
                    let numeric = f.set_num_format("#,##0");
                    s.write_number_with_format(r, 2, row.load, &numeric)?;
                    s.write_number_with_format(r, 3, row.bbox, &numeric)?;
                    s.write_number_with_format(
                        r,
                        5,
                        (row.score * 10.).round_ties_even() / 10.,
                        &bold.set_num_format("0.0"),
                    )?;
                }
                r += 1;
            }
            r += 2;
        }
    }
    Ok(())
}
impl DailyDiffRecord {
    pub fn missing_bbox(&self) -> bool {
        self.kind == "pending_rework"
            && ((self.wl_bbox > 0. && self.rw_bbox <= 0. && self.rw_frames > 0.)
                || (self.rw_bbox > 0. && self.wl_bbox <= 0. && self.wl_frames > 0.))
    }
    pub fn badge(&self) -> &'static str {
        let task = self.reason.contains("Sai Task");
        let id = [
            "Sai ID Job",
            "Lệch ID Job",
            "Sai Task & ID Job",
            "Sai Task/ID Job",
        ]
        .iter()
        .any(|p| self.reason.contains(p));
        if self.missing_bbox() {
            "⏳ Chưa nhập BBOX"
        } else if self.kind == "pending_rework" {
            "⏳ Chưa có data"
        } else if task && id {
            "⚠ SAI TASK / ID"
        } else if task {
            "⚠ SAI TASK"
        } else if self.reason.contains("Sai Frame") {
            "⚠ SAI FRAME"
        } else if id {
            "⚠ SAI ID JOB"
        } else {
            "⚠ KHÔNG KHỚP"
        }
    }
    fn display_range(&self) -> String {
        if !self.wl_range.is_empty() && !self.rw_range.is_empty() && self.wl_range != self.rw_range
        {
            format!("Work Log:{} ≠ Review:{}", self.wl_range, self.rw_range)
        } else if !self.wl_range.is_empty() {
            self.wl_range.clone()
        } else if !self.rw_range.is_empty() {
            self.rw_range.clone()
        } else {
            "—".into()
        }
    }
}
fn detail(row: &AggregatedRow) -> String {
    let mut parts = vec![];
    for (i, label) in ["Không khớp", "Chưa có Review", "Chưa nhập BBOX"]
        .iter()
        .enumerate()
    {
        let dates: BTreeSet<_> = row
            .daily_diffs
            .iter()
            .filter(|d| match i {
                0 => d.kind == "mismatch",
                1 => d.kind == "pending_rework" && !d.missing_bbox(),
                _ => d.missing_bbox(),
            })
            .map(|d| d.date)
            .collect();
        if !dates.is_empty() {
            parts.push(format!(
                "{label}: {}",
                dates
                    .iter()
                    .map(|d| d.format("%m/%d").to_string())
                    .collect::<Vec<_>>()
                    .join(", ")
            ))
        }
    }
    parts.join(" | ")
}
fn audit(s: &mut Worksheet, report: &ReportResult) -> X {
    widths(s, &[16, 14, 16, 16, 13, 28, 16, 16, 13, 16, 26, 14, 36])?;
    let source = if report.source_mode == "worklog" {
        "Work Log + Note"
    } else {
        "Review (#IMAGE)"
    };
    let review = if report.rework_date_mode == "col_v" {
        "Ngày làm việc (Cột V)"
    } else {
        "DATE (Cột A)"
    };
    title(
        s,
        0,
        11,
        &format!(
            "ĐỐI CHIẾU WORK LOG VS REVIEW ({}) | Nguồn chọn: {source} | Lọc Review theo: {review}",
            period(report)
        ),
    )?;
    header(s, 1, AUDIT_HEADERS)?;
    let mut r = 2;
    for a in &report.all_rows {
        let (fill, status) = if mismatch(a) {
            (WARN, "⚠ KHÔNG KHỚP")
        } else if a.daily_diffs.is_empty() {
            (OK, "✓ Khớp")
        } else if a.daily_diffs.iter().all(DailyDiffRecord::missing_bbox) {
            (INFO, "⏳ Chưa nhập BBOX")
        } else {
            (INFO, "⏳ Chưa có data")
        };
        let f = if fill == OK {
            ui()
        } else {
            ui().set_background_color(fill)
        };
        s.write_string_with_format(r, 0, &a.task, &f)?;
        s.write_string_with_format(r, 1, &a.annotator, &f)?;
        for (i, v) in [
            a.wl_frames,
            a.rw_frames,
            a.wl_frames - a.rw_frames,
            a.wl_bbox,
            a.rw_bbox,
            a.wl_bbox - a.rw_bbox,
            a.note_count as f64,
        ]
        .into_iter()
        .enumerate()
        {
            s.write_number_with_format(r, i as u16 + 2, v, &f)?;
        }
        s.write_string_with_format(
            r,
            9,
            status,
            &f.clone().set_bold().set_background_color(fill),
        )?;
        s.write_string_with_format(r, 10, detail(a), &f)?;
        r += 1;
    }
    if !report.daily_diffs.is_empty() {
        let real = report
            .daily_diffs
            .iter()
            .filter(|d| d.kind == "mismatch")
            .count();
        let pending = report.daily_diffs.len() - real;
        r += 2;
        title(s,r,13,&format!("CHI TIẾT ĐỐI CHIẾU THEO FRAME START/END: {real} BLOCK KHÔNG KHỚP · {pending} BLOCK CHƯA CÓ DATA / BBOX"))?;
        header(s, r + 1, DIFF_HEADERS)?;
        r += 2;
        for d in &report.daily_diffs {
            let f = ui().set_background_color(if d.kind == "pending_rework" {
                INFO
            } else {
                WARN
            });
            for (c, v) in [
                d.badge().into(),
                d.annotator.clone(),
                d.date.to_string(),
                d.rw_date.map_or_else(|| "—".into(), |v| v.to_string()),
                d.task.clone(),
                d.display_range(),
            ]
            .into_iter()
            .enumerate()
            {
                s.write_string_with_format(r, c as u16, v, &f)?;
            }
            let mw = d.wl_frames > 0. && d.rw_bbox > 0. && d.wl_bbox <= 0.;
            let mr = d.rw_frames > 0. && d.wl_bbox > 0. && d.rw_bbox <= 0.;
            for (i, v) in [
                d.wl_frames,
                d.rw_frames,
                d.wl_frames - d.rw_frames,
                d.wl_bbox,
                d.rw_bbox,
                d.wl_bbox - d.rw_bbox,
            ]
            .into_iter()
            .enumerate()
            {
                let c = 6 + i as u16;
                if (i == 3 && mw) || (i == 4 && mr) || (i == 5 && (mw || mr)) {
                    s.write_string_with_format(r, c, "—", &f)?;
                } else {
                    s.write_number_with_format(r, c, v, &f)?;
                }
            }
            s.write_string_with_format(r, 12, &d.reason, &f)?;
            r += 1;
        }
    }
    r += 2;
    title(
        s,
        r,
        6,
        &format!(
            "CHI TIẾT EXCEL NOTES ĐỌC ĐƯỢC TỪ WORK LOG ({} notes)",
            report.filtered_notes.len()
        ),
    )?;
    header(s, r + 1, NOTE_HEADERS)?;
    r += 2;
    for n in &report.filtered_notes {
        let f = ui();
        s.write_string_with_format(r, 0, &n.annotator_display, &f)?;
        s.write_string_with_format(r, 1, n.date.to_string(), &f)?;
        s.write_string_with_format(r, 2, &n.task, &f)?;
        s.write_number_with_format(r, 3, n.frames_in_cell, &f)?;
        if let Some(bb) = n.parsed_bbox {
            s.write_number_with_format(r, 4, bb as f64, &f)?;
        }
        s.write_string_with_format(r, 5, n.raw_note.replace('\n', " | "), &f)?;
        r += 1;
    }
    Ok(())
}
pub fn export_excel(
    path: &Path,
    report: &ReportResult,
    selected: [bool; 5],
    highlight: bool,
) -> Result<()> {
    if !selected.contains(&true) {
        return Err("Chọn ít nhất một sheet".into());
    }
    let mut wb = Workbook::new();
    for (i, name) in SHEETS.iter().enumerate() {
        if !selected[i] {
            continue;
        }
        let ws = wb.add_worksheet();
        ws.set_name(*name)?;
        match i {
            0 => task(ws, report, highlight)?,
            1 => annotator(ws, report, highlight)?,
            2 => inspector(ws, report)?,
            3 => ranks(ws, report)?,
            _ => audit(ws, report)?,
        }
    }
    let dir = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    let mut tmp = tempfile::NamedTempFile::new_in(dir)?;
    wb.save_to_writer(tmp.as_file_mut())?;
    tmp.persist(path)?;
    Ok(())
}
