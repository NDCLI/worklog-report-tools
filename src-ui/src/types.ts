export interface Settings {
  worklog_path: string; rework_path: string; dist_path: string;
  source_mode: string; source_type: string; theme: string;
  sp_wl_url: string; sp_rw_url: string; sp_dist_url: string;
}
export interface Startup { version:string; update_failed:boolean; settings: Settings; host: string | null; check: boolean }
export interface DatasetInfo {
  tasks: string[]; inspectors: string[]; annotators: Record<string,string>;
  min_date: string | null; max_date: string | null; warnings: string[];
}
export interface Query { start: string; end: string; mode: string; people:string[]; tasks:string[]; inspectors:string[] }
export interface Update { version:string; changelog:string; bytes:number }
export interface Rank { name:string; load:number; bbox:number; error:number; score:number }
export type Drill = (inspector:boolean, person:string, task?:string)=>void;
export type Diff = DailyDiffRecord | ReviewerDiffRecord;

export interface WorklogNoteRecord {
  annotator_key: string;
  annotator_display: string;
  sheet_name: string;
  date: string;
  task: string;
  cell_ref: string;
  frames_in_cell: number;
  parsed_bbox: number | null;
  raw_note: string;
}

export interface DailyDiffRecord {
  date: string;
  task: string;
  annotator_key: string;
  annotator: string;
  wl_frames: number;
  rw_frames: number;
  wl_bbox: number;
  rw_bbox: number;
  wl_cells: string;
  rw_rows: string;
  reason: string;
  kind: string;
  rw_date: string | null;
  job_id: string;
  wl_range: string;
  rw_range: string;
  inspectors: string[];
}

export interface AggregatedRow {
  task: string;
  annotator_key: string;
  annotator: string;
  work_load: number;
  work_bbox: number;
  work_time: number;
  err_first: number;
  err_second: number;
  err_first_bbox: number;
  err_second_bbox: number;
  wl_frames: number;
  wl_bbox: number;
  rw_frames: number;
  rw_bbox: number;
  note_count: number;
  daily_diffs: DailyDiffRecord[];
}

export interface TaskSummary {
  task: string;
  rows: AggregatedRow[];
  total_work_load: number;
  total_work_bbox: number;
  total_work_time: number;
  total_err_first: number;
  total_err_second: number;
  total_err_first_bbox: number;
  total_err_second_bbox: number;
}

export interface InspectorWorkerRow {
  inspector_key: string;
  inspector: string;
  annotator_key: string;
  annotator: string;
  work_load: number;
  work_bbox: number;
  work_time: number;
  err_first: number;
  err_second: number;
  err_first_bbox: number;
  err_second_bbox: number;
}

export interface InspectorSummary {
  inspector_key: string;
  inspector: string;
  rows: InspectorWorkerRow[];
  total_work_load: number;
  total_work_bbox: number;
  total_work_time: number;
  total_err_first: number;
  total_err_second: number;
  total_err_first_bbox: number;
  total_err_second_bbox: number;
}

export interface ReviewerDiffRecord {
  date: string;
  rw_date: string | null;
  inspector_key: string;
  inspector: string;
  annotator: string;
  task: string;
  job_id: string;
  wl_range: string;
  rw_range: string;
  ann_range: string;
  wl_frames: number;
  rw_frames: number;
  ann_frames: number;
  wl_bbox: number;
  rw_bbox: number;
  ann_bbox: number;
  wl_cells: string;
  rw_rows: string;
  ann_cells: string;
  reason: string;
  kind: string;
}

export interface ReviewerAuditSummaryRow {
  task: string;
  inspector_key: string;
  inspector: string;
  wl_frames: number;
  rw_frames: number;
  wl_bbox: number;
  rw_bbox: number;
  wl_time: number;
  rw_time: number;
  ann_frames: number;
  ann_bbox: number;
  note_count: number;
  daily_diffs: ReviewerDiffRecord[];
}

export interface ReportResult {
  start_date: string;
  end_date: string;
  source_mode: string;
  rework_date_mode: string;
  task_groups: TaskSummary[];
  annotator_rows: AggregatedRow[];
  all_rows: AggregatedRow[];
  filtered_notes: WorklogNoteRecord[];
  daily_diffs: DailyDiffRecord[];
  inspector_groups: InspectorSummary[];
  reviewer_audit_rows: ReviewerAuditSummaryRow[];
  reviewer_daily_diffs: ReviewerDiffRecord[];
  reviewer_notes: WorklogNoteRecord[];
  ranking: Rank[][];
}
