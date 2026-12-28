use calamine::{open_workbook, Reader, Xlsx};
use chrono::NaiveDate;
use report_core::{
    audit::{
        distribution::{parse_person_frame_subranges, DistributionIndex},
        worker::merge_job_id_diff_rows,
        Filters,
    },
    cache,
    exporter::{export_excel, SHEETS},
    models::*,
    normalize::*,
    parser::load_dataset,
    report::{build_report, ranking},
};
fn load() -> LoadedDataset {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../tests/fixtures/sample-");
    load_dataset(
        &format!("{root}wl.xlsx"),
        &format!("{root}rw.xlsx"),
        &format!("{root}dist.xlsx"),
        false,
    )
    .unwrap()
}
fn date() -> NaiveDate {
    NaiveDate::from_ymd_opt(2026, 12, 1).unwrap()
}
#[test]
fn xml_and_date_correction() {
    let ds = load();
    assert!(ds.warnings.is_empty());
    assert_eq!(ds.worklog_blocks.len(), 2);
    assert_eq!(ds.worklog_notes.len(), 2);
    let b = &ds.worklog_blocks[0];
    assert_eq!(b.date, date());
    assert_eq!(b.bbox, 14);
    assert_eq!(ds.worklog_daily[0].work_time, 2.);
    assert_eq!(ds.reviewer_worklog_blocks[0].annotator_key, "MLINH");
    assert_eq!(ds.rework_records.len(), 2);
    let r = &ds.rework_records[0];
    assert_eq!((r.bbox, r.err_first), (14., 2.));
    assert_eq!(r.task, "DPM_A_TEST");
    assert_eq!(ds.distribution_jobs.len(), 3);
    assert_eq!(ds.distribution_jobs[0].assignee_keys, ["ALPHA", "BETA"]);
    assert_eq!(ds.distribution_jobs[0].reviewer_keys, ["MLINH", "THUY"]);
    assert_eq!(ds.distribution_jobs[1].job_id, "42");
    assert_eq!(ds.distribution_jobs[1].task_name, "Case_1");
    assert_eq!(ds.distribution_jobs[2].cvat_task_id, "6");
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("cache");
    cache::write(&path, &ds).unwrap();
    assert_eq!(cache::read(&path), Some(ds));
    std::fs::write(&path, b"broken").unwrap();
    assert!(cache::read(&path).is_none())
}
#[test]
fn normalize_and_subranges() {
    assert_eq!(
        parse_box_from_note("Box:4 BBOX; 3 lBox=5 box-7 box 8").0,
        Some(27)
    );
    assert_eq!(display_annotator_name("hien.03"), "HIEN_03");
    assert!(task_names_match(
        "dpm_evalset_v2.0\n [No AutoLabel] (1-2)",
        "evalset_v2.0 [No AutoLabel]"
    ));
    assert!(!task_names_match("TaskABC", "TaskA"));
    assert_eq!(
        parse_person_frame_subranges("A(1-3); B(4-); A(7-)", "A", (0, 9)),
        [(1, 3), (7, 9)]
    );
    assert_eq!(
        parse_person_frame_subranges("A(7-99)", "A", (0, 9)),
        [(0, 9)]
    );
}
#[test]
fn historical_coverage_ignores_filters() {
    let mut ds = load();
    let mut b = ds.worklog_blocks[0].clone();
    b.start_frame = Some(500);
    b.end_frame = Some(787);
    b.frames = 288.;
    let mut old = b.clone();
    old.date = NaiveDate::from_ymd_opt(2026, 9, 1).unwrap();
    old.start_frame = Some(0);
    old.end_frame = Some(449);
    old.task = "DPM_M_TEST".into();
    ds.distribution_jobs.truncate(1);
    let job = &mut ds.distribution_jobs[0];
    job.end_frame = 499;
    job.assignee_raw = "Alpha".into();
    let check = |prior: &WorklogBlockRecord| {
        let history = [prior.clone(), b.clone()];
        let idx = DistributionIndex::new(&ds.distribution_jobs, &history);
        idx.diagnose_worklog_dist(&b, &[], &[], false)
    };
    assert!(check(&old).contains("chỉ còn 50 frame"));
    old.end_frame = Some(499);
    assert!(check(&old).contains("đã ghi đủ"));
    old.end_frame = Some(100);
    assert!(check(&old).contains("Sai Frame"));
}
#[test]
fn duplicate_job_and_corrected_worker_id() {
    let ds = load();
    let idx = DistributionIndex::new(&ds.distribution_jobs, &ds.worklog_blocks);
    let mut b = ds.worklog_blocks[0].clone();
    b.start_frame = Some(200);
    b.end_frame = Some(210);
    assert!(idx
        .diagnose_worklog_dist(&b, &[], &[], false)
        .contains("Sai Frame"));
    b.job_name = "Unknown".into();
    assert!(idx
        .diagnose_worklog_dist(&b, &[], &[], false)
        .contains("Sai Task"));
    let r = build_report(&ds, date(), date(), &Filters::default(), "rework");
    assert_eq!(r.inspector_groups[0].total_work_load, 20.);
    assert_eq!(r.reviewer_daily_diffs[0].ann_frames, 10.);
    assert_eq!(r.reviewer_daily_diffs[0].annotator, "ALPHA");
    assert!(r.reviewer_daily_diffs[0].reason.contains("Sai ID Job"));
    assert_eq!(ranking(&r, false, true).len(), 2);
}
#[test]
fn merge_only_adjacent_distinct_reviews() {
    let mut a = DailyDiffRecord {
        kind: "mismatch".into(),
        reason: "Work Log · Sai ID Job: 5 → 7".into(),
        wl_range: "1~4".into(),
        rw_range: "1~4".into(),
        rw_rows: "A!R1".into(),
        wl_frames: 4.,
        ..Default::default()
    };
    let mut b = a.clone();
    b.wl_range = "5~8".into();
    b.rw_range = b.wl_range.clone();
    b.rw_rows = "A!R2".into();
    let result = merge_job_id_diff_rows(&[a.clone(), b.clone()]);
    assert_eq!(result.len(), 1);
    assert_eq!(result[0].wl_range, "1~8");
    assert_eq!(result[0].wl_frames, 8.);
    a.rw_rows = b.rw_rows.clone();
    assert_eq!(merge_job_id_diff_rows(&[a, b]).len(), 2);
}
#[test]
fn live_formulas_and_sheet_selection() {
    let ds = load();
    let report = build_report(&ds, date(), date(), &Filters::default(), "rework");
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("report.xlsx");
    export_excel(&path, &report, [true; 5], true).unwrap();
    let mut wb: Xlsx<_> = open_workbook(&path).unwrap();
    assert_eq!(wb.sheet_names(), SHEETS);
    let task = wb.worksheet_formula("Task").unwrap();
    assert_eq!(task.get_value((2, 9)).unwrap(), "IF(E3>0,C3/E3,0)");
    assert!(task.get_value((2, 14)).unwrap().contains("SUM(C3:C4)"));
    assert_eq!(
        wb.worksheet_formula("Inspector")
            .unwrap()
            .get_value((4, 2))
            .unwrap(),
        "SUM(C3:C4)"
    );
    assert_eq!(
        wb.worksheet_range("Inspector")
            .unwrap()
            .get_value((4, 0))
            .unwrap()
            .to_string(),
        "TỔNG"
    );
    drop(wb);
    {
        use std::io::Read;
        let mut zip = zip::ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
        let mut read = |name: &str| {
            let mut xml = String::new();
            zip.by_name(name).unwrap().read_to_string(&mut xml).unwrap();
            xml
        };
        let task = read("xl/worksheets/sheet1.xml");
        for required in [
            r#"topLeftCell="C3""#,
            r#"ref="A3:A4""#,
            r#"ref="O3:O4""#,
            r#"ht="54""#,
            r#"width="11""#,
        ] {
            assert!(task.contains(required), "Missing {required}");
        }
        assert!(read("xl/worksheets/sheet2.xml").contains(r#"topLeftCell="B3""#));
        assert!(read("xl/worksheets/sheet3.xml").contains(r#"ref="K3:K4""#));
        let styles = read("xl/styles.xml");
        // Follow each anchor's style to its border, independently of style IDs.
        let border_for = |sheet: &str, addr: &str| {
            let marker = format!(r#"<c r="{addr}" s=""#);
            let index = |tail: &str| tail.split('"').next().unwrap().parse::<usize>().unwrap();
            let style = index(sheet.split_once(&marker).unwrap().1);
            let xf = styles
                .split_once("<cellXfs ")
                .unwrap()
                .1
                .split("<xf ")
                .nth(style + 1)
                .unwrap();
            let border = index(xf.split_once("borderId=\"").unwrap().1);
            styles
                .split("<border>")
                .nth(border + 1)
                .unwrap()
                .split("</border>")
                .next()
                .unwrap()
                .to_string()
        };
        let inspector = read("xl/worksheets/sheet3.xml");
        for (xml, addr) in [
            (&task, "A3"),
            (&task, "N3"),
            (&task, "O3"),
            (&inspector, "A3"),
            (&inspector, "K3"),
        ] {
            let border = border_for(xml, addr);
            assert!(
                border.contains(r#"<bottom style="thin"><color rgb="FFBFBFBF""#),
                "{addr} {border}"
            );
        }
        for expected in [
            "Times New Roman",
            "Segoe UI",
            "FF333333",
            "FF444444",
            "FFE2EFDA",
            "FFF8F9FA",
            "0%",
        ] {
            assert!(styles.contains(expected), "Missing {expected}");
        }
    }
    export_excel(&path, &report, [false, true, false, false, true], false).unwrap();
    let wb: Xlsx<_> = open_workbook(path).unwrap();
    assert_eq!(wb.sheet_names(), ["Annotator", "Audit_&_Notes"]);
}
#[test]
fn confirmed_review_precedes_wrong_frame_and_family_scope() {
    let mut ds = load();
    let mut job = ds.distribution_jobs[2].clone();
    job.job_id = "77".into();
    job.assignee_keys = vec!["ALPHA".into()];
    ds.distribution_jobs.push(job.clone());
    for s in ["PPE", "CPPE", "OD", "OD_V1.2", "OD_V2.2"] {
        job.sheet_name = s.into();
        ds.distribution_jobs.push(job.clone());
    }
    let idx = DistributionIndex::new(&ds.distribution_jobs, &ds.worklog_blocks);
    assert_eq!(idx.mode_sheets("OD"), ["OD", "OD_V1.2", "OD_V2.2"]);
    assert_eq!(idx.mode_sheets("PPE_REW"), ["PPE", "CPPE"]);
    assert_eq!(idx.mode_family("DPM_M_TEST"), "DPM");
    let mut b = ds.worklog_blocks[0].clone();
    b.start_frame = Some(240);
    b.end_frame = Some(249);
    let mut r = ds.rework_records[0].clone();
    r.start_frame = b.start_frame;
    r.end_frame = b.end_frame;
    r.job_id = "77".into();
    assert!(idx
        .diagnose_worklog_dist(&b, &[&r], &[], false)
        .contains("Sai Task & ID Job"));
}
