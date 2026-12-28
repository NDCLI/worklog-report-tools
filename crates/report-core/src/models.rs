use chrono::NaiveDate;
use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct WorklogNoteRecord {
    pub annotator_key: String,
    pub annotator_display: String,
    pub sheet_name: String,
    pub date: NaiveDate,
    pub task: String,
    pub cell_ref: String,
    pub frames_in_cell: f64,
    pub parsed_bbox: Option<i64>,
    pub raw_note: String,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct WorklogBlockRecord {
    pub annotator_key: String,
    pub annotator_display: String,
    pub sheet_name: String,
    pub date: NaiveDate,
    pub task: String,
    pub job_id: String,
    pub start_frame: Option<i64>,
    pub end_frame: Option<i64>,
    pub frames: f64,
    pub bbox: i64,
    pub cell_ref: String,
    pub job_name: String,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct DistributionJobRecord {
    pub sheet_name: String,
    pub row_num: usize,
    pub task_name: String,
    pub task_name_key: String,
    pub job_url: String,
    pub job_id: String,
    pub start_frame: i64,
    pub end_frame: i64,
    pub assignee_raw: String,
    pub assignee_keys: Vec<String>,
    pub cvat_task_id: String,
    pub reviewer_raw: String,
    pub reviewer_keys: Vec<String>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct WorklogDailyRecord {
    pub annotator_key: String,
    pub annotator_display: String,
    pub sheet_name: String,
    pub date: NaiveDate,
    pub task: String,
    pub frames: f64,
    pub bbox: i64,
    pub work_time: f64,
    pub cell_refs: Vec<String>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct ReworkRecord {
    pub sheet_name: String,
    pub row_num: usize,
    pub date_inspect: Option<NaiveDate>,
    pub date_work: Option<NaiveDate>,
    pub task: String,
    pub worker_key: String,
    pub worker_display: String,
    pub inspector: String,
    pub job_url: String,
    pub frames: f64,
    pub bbox: f64,
    pub err_first: f64,
    pub err_first_bbox: f64,
    pub err_second: f64,
    pub err_second_bbox: f64,
    pub work_time: f64,
    pub notes: String,
    pub job_id: String,
    pub start_frame: Option<i64>,
    pub end_frame: Option<i64>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct LoadedDataset {
    pub worklog_path: String,
    pub rework_path: String,
    pub distribution_path: String,
    pub worklog_daily: Vec<WorklogDailyRecord>,
    pub worklog_blocks: Vec<WorklogBlockRecord>,
    pub worklog_notes: Vec<WorklogNoteRecord>,
    pub reviewer_worklog_daily: Vec<WorklogDailyRecord>,
    pub reviewer_worklog_blocks: Vec<WorklogBlockRecord>,
    pub reviewer_worklog_notes: Vec<WorklogNoteRecord>,
    pub rework_records: Vec<ReworkRecord>,
    pub distribution_jobs: Vec<DistributionJobRecord>,
    pub annotators: BTreeMap<String, String>,
    pub tasks: Vec<String>,
    pub min_date: Option<NaiveDate>,
    pub max_date: Option<NaiveDate>,
    pub warnings: Vec<String>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct DailyDiffRecord {
    pub date: NaiveDate,
    pub task: String,
    pub annotator_key: String,
    pub annotator: String,
    pub wl_frames: f64,
    pub rw_frames: f64,
    pub wl_bbox: f64,
    pub rw_bbox: f64,
    pub wl_cells: String,
    pub rw_rows: String,
    pub reason: String,
    pub kind: String,
    pub rw_date: Option<NaiveDate>,
    pub job_id: String,
    pub wl_range: String,
    pub rw_range: String,
    pub inspectors: Vec<String>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct AggregatedRow {
    pub task: String,
    pub annotator_key: String,
    pub annotator: String,
    pub work_load: f64,
    pub work_bbox: f64,
    pub work_time: f64,
    pub err_first: f64,
    pub err_second: f64,
    pub err_first_bbox: f64,
    pub err_second_bbox: f64,
    pub wl_frames: f64,
    pub wl_bbox: f64,
    pub rw_frames: f64,
    pub rw_bbox: f64,
    pub note_count: usize,
    pub daily_diffs: Vec<DailyDiffRecord>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct TaskSummary {
    pub task: String,
    pub rows: Vec<AggregatedRow>,
    pub total_work_load: f64,
    pub total_work_bbox: f64,
    pub total_work_time: f64,
    pub total_err_first: f64,
    pub total_err_second: f64,
    pub total_err_first_bbox: f64,
    pub total_err_second_bbox: f64,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct InspectorWorkerRow {
    pub inspector_key: String,
    pub inspector: String,
    pub annotator_key: String,
    pub annotator: String,
    pub work_load: f64,
    pub work_bbox: f64,
    pub work_time: f64,
    pub err_first: f64,
    pub err_second: f64,
    pub err_first_bbox: f64,
    pub err_second_bbox: f64,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct InspectorSummary {
    pub inspector_key: String,
    pub inspector: String,
    pub rows: Vec<InspectorWorkerRow>,
    pub total_work_load: f64,
    pub total_work_bbox: f64,
    pub total_work_time: f64,
    pub total_err_first: f64,
    pub total_err_second: f64,
    pub total_err_first_bbox: f64,
    pub total_err_second_bbox: f64,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct ReviewerDiffRecord {
    pub date: NaiveDate,
    pub rw_date: Option<NaiveDate>,
    pub inspector_key: String,
    pub inspector: String,
    pub annotator: String,
    pub task: String,
    pub job_id: String,
    pub wl_range: String,
    pub rw_range: String,
    pub ann_range: String,
    pub wl_frames: f64,
    pub rw_frames: f64,
    pub ann_frames: f64,
    pub wl_bbox: f64,
    pub rw_bbox: f64,
    pub ann_bbox: f64,
    pub wl_cells: String,
    pub rw_rows: String,
    pub ann_cells: String,
    pub reason: String,
    pub kind: String,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct ReviewerAuditSummaryRow {
    pub task: String,
    pub inspector_key: String,
    pub inspector: String,
    pub wl_frames: f64,
    pub rw_frames: f64,
    pub wl_bbox: f64,
    pub rw_bbox: f64,
    pub wl_time: f64,
    pub rw_time: f64,
    pub ann_frames: f64,
    pub ann_bbox: f64,
    pub note_count: usize,
    pub daily_diffs: Vec<ReviewerDiffRecord>,
}

#[derive(Debug, Default, Clone, Serialize, Deserialize, PartialEq)]
pub struct ReportResult {
    pub start_date: NaiveDate,
    pub end_date: NaiveDate,
    pub source_mode: String,
    pub rework_date_mode: String,
    pub task_groups: Vec<TaskSummary>,
    pub annotator_rows: Vec<AggregatedRow>,
    pub all_rows: Vec<AggregatedRow>,
    pub filtered_notes: Vec<WorklogNoteRecord>,
    pub daily_diffs: Vec<DailyDiffRecord>,
    pub inspector_groups: Vec<InspectorSummary>,
    pub reviewer_audit_rows: Vec<ReviewerAuditSummaryRow>,
    pub reviewer_daily_diffs: Vec<ReviewerDiffRecord>,
    pub reviewer_notes: Vec<WorklogNoteRecord>,
}
