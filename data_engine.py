import datetime
import hashlib
import os
import pickle
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

try:
    from python_calamine import CalamineWorkbook as _CalamineWorkbook
except Exception:  # pragma: no cover - optional fast Rust Excel reader
    _CalamineWorkbook = None

CACHE_SCHEMA_VERSION = "v2.19.1"
_CELL_REF_ROW_RE = re.compile(r"^([A-Z]+)(\d+)$")


def _clean_calamine_val(v):
    """Normalize python-calamine cell values to match openpyxl data_only=True semantics."""
    if v == "":
        return None
    return v


def _clean_calamine_rows(raw_rows: List[list], max_col: Optional[int] = None) -> List[list]:
    """Convert empty strings from python-calamine to None (matching openpyxl values_only=True)."""
    if max_col is not None:
        return [
            [None if v == "" else v for v in r[:max_col]]
            for r in raw_rows
        ]
    return [
        [None if v == "" else v for v in r]
        for r in raw_rows
    ]


def _extract_xlsx_merged_and_hyperlinks(
    xlsx_path: str,
) -> Tuple[
    Dict[str, List[Tuple[int, int, int, int]]],
    Dict[str, List[Tuple[int, int, int, int, str]]],
]:
    """
    Fast XML reader for <mergeCell ref="A2:A5"/> and <hyperlink ref="C176:C177" .../> across all sheets.
    Matches openpyxl full-DOM behavior where range hyperlinks populate empty cell values with link target/location.
    Returns (merged_by_sheet, hyperlinks_by_sheet) with 0-based (r1, c1, r2, c2) coordinates.
    """
    merged_res: Dict[str, List[Tuple[int, int, int, int]]] = {}
    hl_res: Dict[str, List[Tuple[int, int, int, int, str]]] = {}
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    try:
        with zipfile.ZipFile(xlsx_path, "r") as z:
            namelist = set(z.namelist())
            wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
            wb_rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in wb_rels}
            for sheet_el in wb_xml.findall(f".//{{{ns_main}}}sheet"):
                sname = sheet_el.attrib["name"]
                rid = sheet_el.attrib.get(f"{{{ns_rel}}}id")
                if not rid or rid not in rid_to_target:
                    continue
                target = rid_to_target[rid]
                if not target.startswith("xl/"):
                    target = "xl/" + target.lstrip("/")
                if target not in namelist:
                    continue
                sroot = ET.fromstring(z.read(target))
                ranges: List[Tuple[int, int, int, int]] = []
                for mc in sroot.findall(f".//{{{ns_main}}}mergeCell"):
                    ref = mc.attrib.get("ref")
                    if ref:
                        min_col, min_row, max_col, max_row = range_boundaries(ref)
                        ranges.append((min_row - 1, min_col - 1, max_row - 1, max_col - 1))
                merged_res[sname] = ranges

                hl_els = sroot.findall(f".//{{{ns_main}}}hyperlink")
                if hl_els:
                    sheet_dir, sheet_file = target.rsplit("/", 1)
                    rels_path = f"{sheet_dir}/_rels/{sheet_file}.rels"
                    hl_rel_map: Dict[str, str] = {}
                    if rels_path in namelist:
                        for rel in ET.fromstring(z.read(rels_path)):
                            if "Id" in rel.attrib and "Target" in rel.attrib:
                                hl_rel_map[rel.attrib["Id"]] = rel.attrib["Target"]
                    hls: List[Tuple[int, int, int, int, str]] = []
                    for hl in hl_els:
                        ref = hl.attrib.get("ref")
                        if not ref:
                            continue
                        hl_rid = hl.attrib.get(f"{{{ns_rel}}}id")
                        hl_val = (
                            (hl_rel_map.get(hl_rid, "") if hl_rid else "")
                            or hl.attrib.get("location", "")
                            or hl.attrib.get("display", "")
                        )
                        if not hl_val:
                            continue
                        min_col, min_row, max_col, max_row = range_boundaries(ref)
                        hls.append((min_row - 1, min_col - 1, max_row - 1, max_col - 1, hl_val))
                    hl_res[sname] = hls
    except Exception:
        pass
    return merged_res, hl_res


def _parsed_cache_dir() -> str:
    appdata = os.environ.get("APPDATA") or os.path.expanduser("~")
    candidates = [
        os.path.join(appdata, "WorklogReportPro", "parsed_cache"),
        os.path.join(tempfile.gettempdir(), "WorklogReportPro_parsed_cache"),
    ]
    for d in candidates:
        try:
            os.makedirs(d, exist_ok=True)
            return d
        except Exception:
            continue
    return tempfile.gettempdir()


def _file_cache_sig(path: str) -> Optional[Tuple[str, str, int, int]]:
    if not path or not os.path.isfile(path):
        return None
    st = os.stat(path)
    norm_p = os.path.normcase(os.path.abspath(path))
    return (CACHE_SCHEMA_VERSION, norm_p, int(st.st_size), int(st.st_mtime_ns))


def _cache_file_path(kind: str, key_obj) -> str:
    digest = hashlib.blake2b(repr(key_obj).encode("utf-8"), digest_size=16).hexdigest()
    return os.path.join(_parsed_cache_dir(), f"{kind}_{CACHE_SCHEMA_VERSION}_{digest}.pkl")


def _read_pickle_cache(cache_path: str, expected_key):
    try:
        if not os.path.isfile(cache_path):
            return None
        with open(cache_path, "rb") as f:
            saved_key, payload = pickle.load(f)
        if saved_key == expected_key:
            return payload
    except Exception:
        try:
            os.remove(cache_path)
        except Exception:
            pass
    return None


def _write_pickle_cache(cache_path: str, key_obj, payload) -> None:
    tmp_path = f"{cache_path}.{os.getpid()}.tmp"
    try:
        with open(tmp_path, "wb") as f:
            pickle.dump((key_obj, payload), f, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(tmp_path, cache_path)
    except Exception:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass


MONTH_MAP = {
    "january": 1, "jan": 1,
    "february": 2, "feb": 2,
    "march": 3, "mar": 3,
    "april": 4, "apr": 4,
    "may": 5,
    "june": 6, "jun": 6,
    "july": 7, "jul": 7,
    "august": 8, "aug": 8,
    "september": 9, "sep": 9, "sept": 9,
    "october": 10, "oct": 10,
    "november": 11, "nov": 11,
    "december": 12, "dec": 12,
}

# Preferred display names matching team report conventions
PREFERRED_DISPLAY_NAMES = {
    "CLINH": "CLINH",
    "DHIEN": "DHIEN",
    "DUNG": "DUNG",
    "HOA": "HOA",
    "HOAHT": "HOA.ht",
    "HUONG": "HUONG",
    "HUYEN": "HUYEN",
    "LANH": "LANH",
    "MAI": "MAI",
    "NMAI": "NMAI",
    "OANH": "OANH",
    "TIEN": "TIEN",
    "TOAN": "TOAN",
    "TONG": "TONG",
    "TU": "TU",
    "TUYET": "TUYET",
    "CHINH": "CHINH",
    "TAM": "TAM",
    # 7 First Reviewers (INSPECTOR Lần 1)
    "MLINH": "MLINH",
    "THUY": "THUY",
    "NGAN": "NGAN",
    "XUAN": "XUAN",
    "HIEN03": "HIEN_03",
    "KNGAN": "KNGAN",
    "NGUYEN": "NGUYEN",
}

FIRST_REVIEWER_KEYS = {
    "MLINH", "THUY", "NGAN", "XUAN", "HIEN03", "KNGAN", "NGUYEN"
}

# Skip sample & legacy sheets in Work_log
SKIP_NON_DATA_WORKLOG_SHEETS = {
    "SAMPLE", "HIEN", "CUC"
}
# Legacy alias kept for compatibility
SKIP_WORKLOG_SHEETS = SKIP_NON_DATA_WORKLOG_SHEETS | {
    "MLINH", "THUY", "NGAN", "XUAN", "HIEN_03", "KNGAN", "NGUYEN"
}


def strip_rew_suffix(task: str) -> str:
    t = normalize_task(task)
    return t[:-4] if t.endswith("_REW") else t

# Skip example & legacy (~1 year old, 2024 / early 2025) sheets in Inspection_And_Rework
SKIP_REWORK_SHEETS = {
    "EXAMPLE(ANPR_ENG_230704)",
    "THUY(",
    "PANKYO (HIEN)",
    "HIEN(HOA,XAY,CLINH,CUC)",
    "CUC (HUE,TAM,HIEN)",
}

# Inactive / legacy people (~1 year old or no longer active)
INACTIVE_ANNOTATOR_KEYS = {
    "CUC", "HIEN", "HUE", "XAY", "PANKYO", "MJ", "SJ", "HJ"
}

SUBROW_KEYWORDS = ("_PASS", "_START", "_END", "START_FRAME", "END_FRAME", "_SKIP")


def normalize_annotator_key(name: str) -> str:
    """Normalize annotator/reviewer name into an alphanumeric uppercase key for reliable matching."""
    if not name:
        return ""
    cleaned = re.sub(r"[^A-Za-z0-9]", "", str(name).strip().upper())
    if cleaned == "MYLINH":
        return "MLINH"
    return cleaned


def display_annotator_name(raw_name: str) -> str:
    key = normalize_annotator_key(raw_name)
    if key in PREFERRED_DISPLAY_NAMES:
        return PREFERRED_DISPLAY_NAMES[key]
    return str(raw_name).strip().upper()


def unique_inspector_names(raw_names: Iterable[str]) -> Tuple[str, ...]:
    names_by_key = {}
    for name in raw_names:
        display = display_annotator_name(name)
        if display:
            key = normalize_annotator_key(name) or display.casefold()
            names_by_key.setdefault(key, display)
    return tuple(sorted(names_by_key.values()))


def normalize_task(task: str) -> str:
    if not task:
        return ""
    return str(task).strip().upper()


def normalize_job_name(name: str) -> str:
    """Normalize Task/Job Name (e.g. 'HOPJT_#2', 'OD_HOPJT_vid_1') for matching against Distribution Sheet."""
    if not name:
        return ""
    return re.sub(r"\s+", "", str(name).strip().upper())


def to_date(val) -> Optional[datetime.date]:
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, str):
        s = val.strip()
        for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y"):
            try:
                return datetime.datetime.strptime(s[:10], fmt).date()
            except ValueError:
                pass
    return None


def parse_box_from_note(note: str) -> Tuple[Optional[int], List[int]]:
    """
    Parse BBOX counts from an Excel cell Note.
    Handles formats like:
      - Box: 887 / BBox:179 / box; 230 / box 169 / lBox:727
      - Multiple blocks inside a single note (sums all occurrences)
    Returns (total_or_None, list_of_numbers).
    """
    if not note:
        return None, []
    matches = re.findall(r"(?:b?box|lbox)\s*[:;=\-\s]\s*(\d+)", note, flags=re.IGNORECASE)
    if not matches:
        return None, []
    nums = [int(m) for m in matches]
    return sum(nums), nums


def load_xlsx_comments(xlsx_path: str) -> Dict[str, Dict[str, str]]:
    """
    Fast XML reader for ALL Excel Notes (legacy comments) and Threaded Comments.
    Returns: {sheet_name: {cell_ref (e.g. 'GW32'): comment_text}}
    """
    result: Dict[str, Dict[str, str]] = {}
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_tc = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"

    with zipfile.ZipFile(xlsx_path, "r") as z:
        namelist = set(z.namelist())
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        wb_rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in wb_rels}

        for sheet_el in wb_xml.findall(f".//{{{ns_main}}}sheet"):
            sname = sheet_el.attrib["name"]
            rid = sheet_el.attrib.get(f"{{{ns_rel}}}id")
            if not rid or rid not in rid_to_target:
                continue
            target = rid_to_target[rid]
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")
            sheet_dir, sheet_file = target.rsplit("/", 1)
            rels_path = f"{sheet_dir}/_rels/{sheet_file}.rels"
            c_map: Dict[str, str] = {}
            tc_map: Dict[str, List[str]] = defaultdict(list)

            if rels_path in namelist:
                s_rels = ET.fromstring(z.read(rels_path))
                for rel in s_rels:
                    rtype = rel.attrib.get("Type", "").lower()
                    if "comment" not in rtype:
                        continue
                    ctarget = rel.attrib["Target"]
                    parts = (sheet_dir + "/" + ctarget).split("/")
                    norm: List[str] = []
                    for p in parts:
                        if p == "..":
                            if norm:
                                norm.pop()
                        elif p and p != ".":
                            norm.append(p)
                    cpath = "/".join(norm)
                    if cpath not in namelist:
                        continue
                    croot = ET.fromstring(z.read(cpath))
                    if "threadedcomments" in rtype:
                        for tc in croot.findall(f".//{{{ns_tc}}}threadedComment"):
                            ref = tc.attrib.get("ref")
                            text_el = tc.find(f"{{{ns_tc}}}text")
                            txt = "".join(text_el.itertext()).strip() if text_el is not None else "".join(tc.itertext()).strip()
                            if ref and txt:
                                tc_map[ref].append(txt)
                    else:
                        for c in croot.findall(f".//{{{ns_main}}}comment"):
                            ref = c.attrib.get("ref")
                            txt = "".join(c.itertext()).strip()
                            if ref and txt:
                                c_map[ref] = txt

            # Prefer real threaded comment text over the Excel placeholder text
            for ref, msgs in tc_map.items():
                c_map[ref] = "\n".join(msgs)

            result[sname] = c_map
    return result


@dataclass
class WorklogNoteRecord:
    annotator_key: str
    annotator_display: str
    sheet_name: str
    date: datetime.date
    task: str
    cell_ref: str
    frames_in_cell: float
    parsed_bbox: Optional[int]
    raw_note: str


def _parse_int(val) -> Optional[int]:
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return int(round(val))
    if isinstance(val, str):
        s = val.strip().replace(",", "")
        m = re.search(r"-?\d+", s)
        if m:
            return int(m.group(0))
    return None


def _extract_job_id(url: str) -> str:
    if not url:
        return ""
    m = re.search(r"/jobs/(\d+)", str(url))
    return m.group(1) if m else ""


def _extract_cvat_task_id(url: str) -> str:
    if not url:
        return ""
    m = re.search(r"/tasks/(\d+)", str(url))
    return m.group(1) if m else ""


def _fmt_range(sf: Optional[int], ef: Optional[int]) -> str:
    if sf is not None and ef is not None:
        return f"{sf}~{ef}"
    if sf is not None:
        return f"{sf}~?"
    if ef is not None:
        return f"?~{ef}"
    return ""


@dataclass
class WorklogBlockRecord:
    annotator_key: str
    annotator_display: str
    sheet_name: str
    date: datetime.date
    task: str
    job_id: str
    start_frame: Optional[int]
    end_frame: Optional[int]
    frames: float
    bbox: int
    cell_ref: str
    job_name: str = ""                         # Col E (Job / Task Name, e.g. 'HOPJT_#2', 'OD_HOPJT_vid_1')


@dataclass
class DistributionJobRecord:
    sheet_name: str
    row_num: int
    task_name: str                             # Raw TASK NAME from distribution sheet (e.g. 'HOPJT_#2')
    task_name_key: str                         # Normalized key (e.g. 'HOPJT_#2')
    job_url: str                               # Full JOB URL (e.g. 'http://.../jobs/4410')
    job_id: str                                # Trailing ID after /jobs/ (e.g. '4410')
    start_frame: int
    end_frame: int
    assignee_raw: str = ""                     # Raw NAME column text (e.g. 'C.Linh (33050-)')
    assignee_keys: Tuple[str, ...] = ()        # Normalized annotator keys (e.g. ('CLINH',))
    cvat_task_id: str = ""                     # CVAT Task ID after /tasks/ (e.g. '735')
    reviewer_raw: str = ""                     # Raw INSPECTION column text (e.g. 'Hien.03(32500-32559)')
    reviewer_keys: Tuple[str, ...] = ()        # Normalized reviewer keys (e.g. ('HIEN03',))


@dataclass
class WorklogDailyRecord:
    annotator_key: str
    annotator_display: str
    sheet_name: str
    date: datetime.date
    task: str
    frames: float = 0.0
    bbox: int = 0
    work_time: float = 0.0
    cell_refs: List[str] = field(default_factory=list)


@dataclass
class ReworkRecord:
    sheet_name: str
    row_num: int
    date_inspect: Optional[datetime.date]      # Col A (DATE)
    date_work: Optional[datetime.date]         # Col V (Date of Secondary Review / actual work date)
    task: str
    worker_key: str
    worker_display: str
    inspector: str
    job_url: str
    frames: float                              # Col O row 1
    bbox: float                                # Col O row 2
    err_first: float                           # Col Q (ISSUE FRAME)
    err_first_bbox: float                      # Col R (ISSUE BBOX)
    err_second: float                          # Col S (PANGYO FEEDBACK FRAME)
    err_second_bbox: float                     # Col T (PANGYO FEEDBACK BBOX)
    work_time: float = 0.0                     # Col P (WORKING TIME for 1st Inspector)
    notes: str = ""
    job_id: str = ""
    start_frame: Optional[int] = None          # Col E (WORKING FRAME START)
    end_frame: Optional[int] = None            # Col F (WORKING FRAME END)


@dataclass
class LoadedDataset:
    worklog_path: str = ""
    rework_path: str = ""
    distribution_path: str = ""
    worklog_daily: List[WorklogDailyRecord] = field(default_factory=list)
    worklog_blocks: List[WorklogBlockRecord] = field(default_factory=list)
    worklog_notes: List[WorklogNoteRecord] = field(default_factory=list)
    reviewer_worklog_daily: List[WorklogDailyRecord] = field(default_factory=list)
    reviewer_worklog_blocks: List[WorklogBlockRecord] = field(default_factory=list)
    reviewer_worklog_notes: List[WorklogNoteRecord] = field(default_factory=list)
    rework_records: List[ReworkRecord] = field(default_factory=list)
    distribution_jobs: List[DistributionJobRecord] = field(default_factory=list)
    annotators: Dict[str, str] = field(default_factory=dict)  # key -> display name
    tasks: List[str] = field(default_factory=list)
    min_date: Optional[datetime.date] = None
    max_date: Optional[datetime.date] = None
    warnings: List[str] = field(default_factory=list)


def _resolve_col_dates(rows: list, month_row_idx: Optional[int], date_row_idx: int) -> Dict[int, datetime.date]:
    """
    Resolve column index -> true datetime.date.
    Fixes Excel sheets where the Month header says 'November' but hidden date serials
    were copied from September/October, or where early cells have a typo year.
    """
    m_row = rows[month_row_idx] if month_row_idx is not None else []
    d_row = rows[date_row_idx]

    # Segment columns by month header
    segments: List[Tuple[int, int, Optional[int]]] = []  # (start_col, end_col, month_num)
    month_starts: List[Tuple[int, int]] = []
    for c_i in range(8, len(d_row)):
        if c_i < len(m_row) and m_row[c_i] is not None:
            m_str = str(m_row[c_i]).strip().lower()
            if m_str in MONTH_MAP:
                month_starts.append((c_i, MONTH_MAP[m_str]))

    if not month_starts:
        # Fallback: trust date cells directly
        col_dates: Dict[int, datetime.date] = {}
        for c_i in range(8, len(d_row)):
            d = to_date(d_row[c_i])
            if d:
                col_dates[c_i] = d
        return col_dates

    # Prefix before first month header (if any)
    if month_starts[0][0] > 8:
        segments.append((8, month_starts[0][0], None))
    for idx, (sc, m_num) in enumerate(month_starts):
        ec = month_starts[idx + 1][0] if idx + 1 < len(month_starts) else len(d_row)
        segments.append((sc, ec, m_num))

    # Determine majority year across the whole date row as fallback
    all_years = [to_date(v).year for v in d_row[8:] if to_date(v) is not None]
    default_year = Counter(all_years).most_common(1)[0][0] if all_years else datetime.date.today().year

    col_dates = {}
    for sc, ec, header_month in segments:
        seg_years = [to_date(d_row[c]).year for c in range(sc, ec) if c < len(d_row) and to_date(d_row[c]) is not None]
        seg_year = Counter(seg_years).most_common(1)[0][0] if seg_years else default_year
        for c in range(sc, ec):
            if c >= len(d_row):
                continue
            v = d_row[c]
            d = to_date(v)
            day = None
            cell_month = None
            cell_year = None
            if d:
                day = d.day
                cell_month = d.month
                cell_year = d.year
            elif isinstance(v, (int, float)) and 1 <= int(v) <= 31:
                day = int(v)

            if day is None:
                continue
            m = header_month if header_month is not None else cell_month
            y = seg_year if header_month is not None else (cell_year or default_year)
            if m and y:
                try:
                    col_dates[c] = datetime.date(y, m, day)
                except ValueError:
                    pass
    return col_dates


def parse_worklog(
    xlsx_path: str, progress_cb=None
) -> Tuple[
    List[WorklogDailyRecord],
    List[WorklogBlockRecord],
    List[WorklogNoteRecord],
    List[str],
    List[WorklogDailyRecord],
    List[WorklogBlockRecord],
    List[WorklogNoteRecord],
]:
    daily_records: List[WorklogDailyRecord] = []
    block_records: List[WorklogBlockRecord] = []
    note_records: List[WorklogNoteRecord] = []
    rev_daily: List[WorklogDailyRecord] = []
    rev_blocks: List[WorklogBlockRecord] = []
    rev_notes: List[WorklogNoteRecord] = []
    warnings: List[str] = []

    if progress_cb:
        progress_cb(5, "Đang đọc toàn bộ Excel Notes trong Work_log...")
    comments_by_sheet = load_xlsx_comments(xlsx_path)

    if progress_cb:
        progress_cb(15, "Đang mở file Work_log...")

    cwb = None
    owb = None
    if _CalamineWorkbook is not None:
        try:
            cwb = _CalamineWorkbook.from_path(xlsx_path)
            sheet_names = list(cwb.sheet_names)
        except Exception:
            cwb = None
    if cwb is None:
        owb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        sheet_names = list(owb.sheetnames)

    total_sheets = max(len(sheet_names), 1)

    for s_idx, sname in enumerate(sheet_names):
        if progress_cb:
            pct = 15 + int((s_idx / total_sheets) * 45)
            progress_cb(pct, f"Đang đọc Work_log sheet: {sname} ({s_idx+1}/{total_sheets})")

        if sname.strip().upper() in SKIP_NON_DATA_WORKLOG_SHEETS:
            continue

        ann_key = normalize_annotator_key(sname)
        if ann_key in INACTIVE_ANNOTATOR_KEYS:
            continue

        if cwb is not None:
            rows = _clean_calamine_rows(cwb.get_sheet_by_name(sname).to_python(skip_empty_area=False))
        else:
            ws = owb[sname]
            rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 5:
            continue

        month_r = None
        date_r = None
        for idx, r in enumerate(rows[:45]):
            if month_r is None and any(str(v).strip().lower() in MONTH_MAP for v in r if v is not None):
                month_r = idx
            if date_r is None and len(r) > 4 and r[4] is not None and str(r[4]).strip().lower() == "job":
                date_r = idx

        # Fallback date row search: row with >= 10 date values in cols >= 8
        if date_r is None:
            for idx, r in enumerate(rows[:45]):
                cnt = sum(1 for v in r[8:] if to_date(v) is not None)
                if cnt >= 10:
                    date_r = idx
                    break

        if date_r is None:
            continue

        col_dates = _resolve_col_dates(rows, month_r, date_r)
        if not col_dates:
            continue

        col_letters = {c_i: get_column_letter(c_i + 1) for c_i in col_dates}
        ann_disp = display_annotator_name(sname)
        c_map = comments_by_sheet.get(sname, {})
        is_first_reviewer = ann_key in FIRST_REVIEWER_KEYS

        # Accumulate per (date, task)
        agg: Dict[Tuple[datetime.date, str], WorklogDailyRecord] = {}

        def get_rec(dt: datetime.date, task: str) -> WorklogDailyRecord:
            k = (dt, task)
            if k not in agg:
                agg[k] = WorklogDailyRecord(
                    annotator_key=ann_key,
                    annotator_display=ann_disp,
                    sheet_name=sname,
                    date=dt,
                    task=task,
                )
            return agg[k]

        # 1. Read MH (Work Time) section above date_r
        in_mh = False
        for r_i in range(date_r):
            r = rows[r_i]
            e_val = str(r[4]).strip().upper() if len(r) > 4 and r[4] is not None else ""
            g_val = str(r[6]).strip().upper() if len(r) > 6 and r[6] is not None else ""
            if e_val == "MH":
                in_mh = True
            elif "FRAME/HOUR" in e_val or g_val == "TOTAL_TIME":
                in_mh = False
            if in_mh and g_val:
                task_name = normalize_task(g_val)
                for c_i, dt in col_dates.items():
                    if c_i < len(r):
                        v = r[c_i]
                        if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0:
                            get_rec(dt, task_name).work_time += float(v)

        # 2. Read Task rows below date_r (Frames + Notes for BBOX + Start/End Frame blocks)
        for r_i in range(date_r + 1, len(rows)):
            r = rows[r_i]
            if len(r) <= 1 or r[1] is None:
                continue
            mode = normalize_task(r[1])
            if not mode or any(kw in mode for kw in SUBROW_KEYWORDS):
                continue
            # Keep _REW tasks ONLY for the 7 First Reviewers; skip any _REW summary row on a Worker sheet
            if mode.endswith("_REW") and not is_first_reviewer:
                continue

            # Job Name (col E), Job ID (col F) and paired start_frame / end_frame sub-rows directly below r_i
            job_name_str = str(r[4]).strip() if (len(r) > 4 and r[4] is not None) else ""
            job_id_val = _parse_int(r[5]) if len(r) > 5 else None
            job_id_str = str(job_id_val) if job_id_val is not None else ""
            start_row, end_row = None, None
            for off in (1, 2, 3):
                if r_i + off < len(rows):
                    sub_r = rows[r_i + off]
                    sub_m = str(sub_r[1] if len(sub_r) > 1 and sub_r[1] is not None else "").strip().upper()
                    if "START" in sub_m:
                        start_row = sub_r
                    elif "END" in sub_m:
                        end_row = sub_r

            row_num_1 = r_i + 1
            r_len = len(r)
            for c_i, dt in col_dates.items():
                v = r[c_i] if c_i < r_len else None
                frames_val = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0 else 0.0
                if frames_val <= 0:
                    continue
                ref = f"{col_letters[c_i]}{row_num_1}"
                note_txt = c_map.get(ref, "") if c_map else ""
                bbox_val = 0

                rec = get_rec(dt, mode)
                rec.frames += frames_val
                if ref not in rec.cell_refs:
                    rec.cell_refs.append(ref)

                # Only count Note BBOX on cells that actually have frames > 0 (ignores stale notes on cleared cells)
                if note_txt:
                    parsed_bb, _ = parse_box_from_note(note_txt)
                    if parsed_bb is not None and parsed_bb > 0:
                        bbox_val = parsed_bb
                        rec.bbox += bbox_val
                        if ref not in rec.cell_refs:
                            rec.cell_refs.append(ref)
                    target_notes = rev_notes if is_first_reviewer else note_records
                    target_notes.append(WorklogNoteRecord(
                        annotator_key=ann_key,
                        annotator_display=ann_disp,
                        sheet_name=sname,
                        date=dt,
                        task=mode,
                        cell_ref=ref,
                        frames_in_cell=frames_val,
                        parsed_bbox=parsed_bb,
                        raw_note=note_txt,
                    ))

                sf = _parse_int(start_row[c_i]) if (start_row is not None and c_i < len(start_row)) else None
                ef = _parse_int(end_row[c_i]) if (end_row is not None and c_i < len(end_row)) else None
                target_blocks = rev_blocks if is_first_reviewer else block_records
                target_blocks.append(WorklogBlockRecord(
                    annotator_key=ann_key,
                    annotator_display=ann_disp,
                    sheet_name=sname,
                    date=dt,
                    task=mode,
                    job_id=job_id_str,
                    start_frame=sf,
                    end_frame=ef,
                    frames=frames_val,
                    bbox=bbox_val,
                    cell_ref=ref,
                    job_name=job_name_str,
                ))

        if is_first_reviewer:
            rev_daily.extend(agg.values())
        else:
            daily_records.extend(agg.values())

    if owb is not None:
        owb.close()
    return daily_records, block_records, note_records, warnings, rev_daily, rev_blocks, rev_notes


def parse_rework(xlsx_path: str, progress_cb=None) -> Tuple[List[ReworkRecord], List[str]]:
    records: List[ReworkRecord] = []
    warnings: List[str] = []

    if progress_cb:
        progress_cb(62, "Đang đọc Notes trong file Inspection & Rework...")
    comments_by_sheet = load_xlsx_comments(xlsx_path)

    if progress_cb:
        progress_cb(68, "Đang mở file Inspection & Rework...")

    cwb = None
    owb = None
    if _CalamineWorkbook is not None:
        try:
            cwb = _CalamineWorkbook.from_path(xlsx_path)
            sheet_names = list(cwb.sheet_names)
        except Exception:
            cwb = None
    if cwb is None:
        owb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        sheet_names = list(owb.sheetnames)

    total_sheets = max(len(sheet_names), 1)

    for s_idx, sname in enumerate(sheet_names):
        if progress_cb:
            pct = 68 + int((s_idx / total_sheets) * 30)
            progress_cb(pct, f"Đang đọc Review sheet: {sname} ({s_idx+1}/{total_sheets})")

        s_up = sname.strip().upper()
        if s_up.startswith("EXAMPLE") or s_up in SKIP_REWORK_SHEETS:
            continue

        if cwb is not None:
            rows = _clean_calamine_rows(cwb.get_sheet_by_name(sname).to_python(skip_empty_area=False), max_col=26)
        else:
            ws = owb[sname]
            rows = list(ws.iter_rows(min_row=1, max_col=26, values_only=True))
        if len(rows) < 2:
            continue

        # Detect header columns dynamically (exact match first, then substring with exclusions)
        header = [re.sub(r"\s+", " ", str(v).strip().upper()) if v is not None else "" for v in rows[0]]

        def find_col(exact_names: List[str], contains_names: List[str], default_idx: int, exclude: List[str] = None) -> int:
            exclude = exclude or []
            for name in exact_names:
                for i, h in enumerate(header):
                    if h == name:
                        return i
            for pat in contains_names:
                for i, h in enumerate(header):
                    if pat in h and not any(ex in h for ex in exclude):
                        return i
            return default_idx

        col_date_a = find_col(["DATE"], ["DATE"], 0, exclude=["REWORK", "SECONDARY"])
        col_task = find_col(["TASK"], ["TASK"], 1)
        col_url = find_col(["JOB(URL)", "JOB (URL)"], ["JOB", "URL"], 2)
        col_tot_fr = find_col(["TOTAL FRAME"], ["TOTAL FRAME"], 3)
        col_start_fr = find_col(["WORKING FRAME START"], ["FRAME START"], 4)
        col_end_fr = find_col(["WORKING FRAME END"], ["FRAME END"], 5)
        col_insp = find_col(["INSPECTOR"], ["INSPECTOR"], 7)
        col_worker = find_col(["WORKER"], ["WORKER"], 8)
        col_img = find_col(["#IMAGE", "IMAGE"], ["#IMAGE", "IMAGE"], 14)
        col_work_time = find_col(["WORKING TIME"], ["WORKING TIME"], 15)
        col_err1 = find_col(["ISSUE FRAME"], ["ISSUE FRAME"], 16, exclude=["NUMBER"])
        col_err1_b = find_col(["ISSUE BBOX"], ["ISSUE BBOX"], 17)
        col_err2 = find_col(["PANGYO FEEDBACK FRAME"], ["FEEDBACK FRAME"], 18)
        col_err2_b = find_col(["PANGYO FEEDBACK BBOX"], ["FEEDBACK BBOX"], 19)
        col_date_v = find_col(["DATE OF SECONDARY REVIEW"], ["SECONDARY REVIEW"], 21, exclude=["REVIEWER"])

        c_map = comments_by_sheet.get(sname, {})
        notes_by_row: Dict[int, List[str]] = defaultdict(list)
        for ref, txt in c_map.items():
            m_ref = _CELL_REF_ROW_RE.match(ref)
            if m_ref:
                notes_by_row[int(m_ref.group(2))].append(f"{ref}: {txt}")

        data_rows = rows[1:]
        n_rows = len(data_rows)

        def cell(row, idx):
            return row[idx] if idx < len(row) else None

        def num(v) -> float:
            return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0

        for i, r in enumerate(data_rows):
            # ONLY read the first (main) row of each block where WORKING FRAME START and END are present.
            # Detail sub-rows below the first row only list individual issue frame numbers and must NEVER be summed!
            sf_val = _parse_int(cell(r, col_start_fr))
            ef_val = _parse_int(cell(r, col_end_fr))
            if sf_val is None or ef_val is None:
                continue

            worker_raw = cell(r, col_worker)
            task_raw = cell(r, col_task)
            if not worker_raw:
                continue

            w_key = normalize_annotator_key(worker_raw)
            if w_key in INACTIVE_ANNOTATOR_KEYS:
                continue

            dt_a = to_date(cell(r, col_date_a))
            dt_v = to_date(cell(r, col_date_v))
            frames = num(cell(r, col_img))

            # Second row of the block holds BBOX in col O (#IMAGE)
            bbox = 0.0
            if i + 1 < n_rows:
                nr = data_rows[i + 1]
                if _parse_int(cell(nr, col_start_fr)) is None and _parse_int(cell(nr, col_end_fr)) is None:
                    bbox = num(cell(nr, col_img))

            # Collect any notes (and fallback TASK if missing on main row) attached to rows belonging to this block
            excel_row_num = i + 2
            block_notes = []
            j = i
            while j < n_rows:
                if j > i and (_parse_int(cell(data_rows[j], col_start_fr)) is not None or _parse_int(cell(data_rows[j], col_end_fr)) is not None):
                    break
                if j > i and not task_raw:
                    sub_task = cell(data_rows[j], col_task)
                    if sub_task and str(sub_task).strip():
                        task_raw = sub_task
                if notes_by_row:
                    rnum = j + 2
                    if rnum in notes_by_row:
                        block_notes.extend(notes_by_row[rnum])
                j += 1

            url_str = str(cell(r, col_url) or "").strip()
            job_id_str = _extract_job_id(url_str)
            base_task = normalize_task(task_raw)
            insp_str = str(cell(r, col_insp) or "").strip()
            e1_fr = num(cell(r, col_err1))
            e1_bb = num(cell(r, col_err1_b))
            e2_fr = num(cell(r, col_err2))
            e2_bb = num(cell(r, col_err2_b))
            notes_joined = " | ".join(block_notes)

            # Worker record (also carries inspector + Col P WORKING TIME for the Reviewer tab)
            records.append(ReworkRecord(
                sheet_name=sname,
                row_num=excel_row_num,
                date_inspect=dt_a,
                date_work=dt_v,
                task=base_task,
                worker_key=w_key,
                worker_display=display_annotator_name(worker_raw),
                inspector=insp_str,
                job_url=url_str,
                frames=frames,
                bbox=bbox,
                err_first=e1_fr,
                err_first_bbox=e1_bb,
                err_second=e2_fr,
                err_second_bbox=e2_bb,
                work_time=num(cell(r, col_work_time)),
                notes=notes_joined,
                job_id=job_id_str,
                start_frame=sf_val,
                end_frame=ef_val,
            ))

    if owb is not None:
        owb.close()
    return records, warnings


def _resolve_missing_rework_tasks(
    rework_records: List[ReworkRecord],
    worklog_blocks: List[WorklogBlockRecord],
) -> None:
    """Infer missing TASK on Rework records by matching Start/End Frame, Frame/BBOX count, and Job ID against Work_log blocks."""
    missing = [r for r in rework_records if not r.task]
    if not missing:
        return

    blocks_by_worker: Dict[str, List[WorklogBlockRecord]] = defaultdict(list)
    for b in worklog_blocks:
        if b.task:
            blocks_by_worker[b.annotator_key].append(b)

    task_by_job_id: Dict[str, Counter] = defaultdict(Counter)
    for r in rework_records:
        if r.task and r.job_id:
            task_by_job_id[r.job_id][r.task] += 1
    for b in worklog_blocks:
        if b.task and b.job_id:
            task_by_job_id[b.job_id][b.task] += 1

    for r in missing:
        ref_dt = r.date_work or r.date_inspect
        cands = blocks_by_worker.get(r.worker_key, [])
        best_task = ""
        best_score = None

        for b in cands:
            same_range = (
                r.start_frame is not None and r.end_frame is not None
                and b.start_frame == r.start_frame and b.end_frame == r.end_frame
            )
            same_fr = abs(b.frames - r.frames) < 1e-6 and r.frames > 0
            same_bb = abs(b.bbox - r.bbox) < 1e-6 and r.bbox > 0
            same_job = bool(r.job_id and b.job_id and r.job_id == b.job_id)
            day_gap = abs((ref_dt - b.date).days) if (ref_dt and b.date) else 999

            tier = None
            if same_range and same_fr and (same_bb or b.bbox == 0 or r.bbox == 0):
                tier = 0
            elif same_range:
                tier = 1
            elif same_job and same_fr:
                tier = 2
            elif same_fr and same_bb and day_gap <= 14:
                tier = 3

            if tier is not None:
                score = (tier, 0 if same_job else 1, 0 if same_bb else 1, 0 if same_fr else 1, day_gap)
                if best_score is None or score < best_score:
                    best_score = score
                    best_task = b.task

        if not best_task and r.job_id and r.job_id in task_by_job_id:
            best_task = task_by_job_id[r.job_id].most_common(1)[0][0]

        r.task = best_task or "UNKNOWN"


def _parse_dist_assignees(raw_val) -> Tuple[str, Tuple[str, ...]]:
    """
    Parse annotator name(s) from Distribution Sheet NAME column.
    Examples:
      'C.Linh (33050-)'              -> ('C.Linh (33050-)', ('CLINH',))
      'Nmai(32500-32744)'            -> ('Nmai(32500-32744)', ('NMAI',))
      'Nmai(0-100) / C.Linh(101-200)' -> (..., ('NMAI', 'CLINH'))
    """
    if raw_val is None:
        return "", ()
    raw_str = str(raw_val).strip()
    if not raw_str:
        return "", ()
    # Remove parenthetical frame hints like '(33050-)' or '(32500-32744)'
    cleaned = re.sub(r"\([^)]*\)", " ", raw_str)
    # Split multiple assignees separated by '/', ',', ';', '+', '&', newline
    parts = re.split(r"[/,;+&\n]+", cleaned)
    keys: List[str] = []
    for p in parts:
        # Remove standalone trailing numbers/ranges if any (keep digits glued to a name, e.g. 'Hien.03' -> HIEN03)
        p_txt = re.sub(r"(?<![A-Za-z0-9._])\d+\s*[-~–—]?\s*\d*\b", " ", p).strip()
        k = normalize_annotator_key(p_txt)
        if k and k not in keys:
            keys.append(k)
    return raw_str, tuple(keys)


def parse_distribution(xlsx_path: str, progress_cb=None) -> Tuple[List[DistributionJobRecord], List[str]]:
    """
    Parse distribution_sheet_<year>.xlsx across all sheets.
    Uses actual Excel merged_cells ranges so vertically merged TASK NAME, JOB URL,
    and Frame cells are resolved accurately even when intermediate NAME rows are blank.
    """
    records: List[DistributionJobRecord] = []
    warnings: List[str] = []

    if progress_cb:
        progress_cb(92, "Đang đọc Distribution Sheet (check ID Job & Name)...")

    cwb = None
    owb = None
    xml_merged_by_sheet, xml_hl_by_sheet = _extract_xlsx_merged_and_hyperlinks(xlsx_path)
    if _CalamineWorkbook is not None:
        try:
            cwb = _CalamineWorkbook.from_path(xlsx_path)
            sheet_names = list(cwb.sheet_names)
        except Exception:
            cwb = None
    if cwb is None:
        owb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        sheet_names = list(owb.sheetnames)

    for sname in sheet_names:
        if cwb is not None:
            sh = cwb.get_sheet_by_name(sname)
            raw_rows = sh.to_python(skip_empty_area=False)
            merged_0based = [(r1, c1, r2, c2) for (r1, c1), (r2, c2) in (sh.merged_cell_ranges or [])]
            if not merged_0based and sname in xml_merged_by_sheet:
                merged_0based = xml_merged_by_sheet[sname]
        else:
            ws = owb[sname]
            raw_rows = [list(r) for r in ws.iter_rows(min_row=1, max_col=20, values_only=True)]
            merged_0based = xml_merged_by_sheet.get(sname, [])
        hl_0based = xml_hl_by_sheet.get(sname, [])

        max_r = len(raw_rows)
        raw_max_c = max((len(r) for r in raw_rows), default=0)
        for _r1, _c1, r2, c2 in merged_0based:
            if r2 + 1 > max_r:
                max_r = r2 + 1
            if c2 + 1 > raw_max_c:
                raw_max_c = c2 + 1
        for _r1, _c1, r2, c2, _hv in hl_0based:
            if r2 + 1 > max_r:
                max_r = r2 + 1
            if c2 + 1 > raw_max_c:
                raw_max_c = c2 + 1
        max_c = min(raw_max_c, 20)
        if max_r < 2 or max_c < 2:
            continue

        # Build exact value grid with hyperlinks & merged cells expanded (0-based indices)
        grid: List[List[object]] = []
        for r_idx in range(max_r):
            if r_idx < len(raw_rows):
                src_r = raw_rows[r_idx]
                row_vals = [
                    (_clean_calamine_val(src_r[c_idx]) if c_idx < len(src_r) else None)
                    for c_idx in range(max_c)
                ]
            else:
                row_vals = [None] * max_c
            grid.append(row_vals)

        merged_interior: set = set()
        for r1, c1, r2, c2 in merged_0based:
            end_r = min(r2 + 1, max_r)
            end_c = min(c2 + 1, max_c)
            for rr in range(r1, end_r):
                for cc in range(c1, end_c):
                    if rr != r1 or cc != c1:
                        merged_interior.add((rr, cc))

        for r1, c1, r2, c2, hl_val in hl_0based:
            if c1 >= max_c or r1 >= max_r:
                continue
            end_r = min(r2 + 1, max_r)
            end_c = min(c2 + 1, max_c)
            for rr in range(r1, end_r):
                for cc in range(c1, end_c):
                    if (rr, cc) not in merged_interior and grid[rr][cc] is None:
                        grid[rr][cc] = hl_val

        for r1, c1, r2, c2 in merged_0based:
            if c1 >= max_c or r1 >= max_r:
                continue
            top_val = grid[r1][c1]
            if top_val is None:
                continue
            end_r = min(r2 + 1, max_r)
            end_c = min(c2 + 1, max_c)
            for rr in range(r1, end_r):
                for cc in range(c1, end_c):
                    if grid[rr][cc] is None:
                        grid[rr][cc] = top_val

        # Dynamically locate header row containing JOB URL / URL and FRAME
        hdr_idx = None
        col_task = 0
        col_url = 1
        col_frame = 2
        col_name = 3
        col_insp: Optional[int] = None
        for r_i, r in enumerate(grid[:20]):
            norm = [re.sub(r"\s+", " ", str(v).strip().upper()) if v is not None else "" for v in r]
            url_i = next((i for i, h in enumerate(norm) if "JOB URL" in h or "JOB_URL" in h or h == "URL" or "JOB(URL)" in h), None)
            fr_i = next((i for i, h in enumerate(norm) if h == "FRAME" or h == "FRAMES" or "FRAME RANGE" in h), None)
            if url_i is not None and fr_i is not None:
                hdr_idx = r_i
                col_url = url_i
                col_frame = fr_i
                tk_i = next((i for i, h in enumerate(norm) if "TASK NAME" in h or "TASK_NAME" in h or h == "TASK" or "JOB NAME" in h), None)
                col_task = tk_i if tk_i is not None else max(0, url_i - 1)
                nm_i = next(
                    (
                        i for i, h in enumerate(norm)
                        if i not in (col_task, col_url, col_frame)
                        and (
                            h == "NAME"
                            or "ANNOTATOR" in h
                            or "WORKER" in h
                            or "ASSIGNEE" in h
                            or ("NAME" in h and "TASK" not in h and "JOB" not in h and "FILE" not in h)
                        )
                    ),
                    None,
                )
                col_name = nm_i if nm_i is not None else (col_frame + 1)
                ins_i = next(
                    (
                        i for i, h in enumerate(norm)
                        if i > col_name and ("INSP" in h or "INPECT" in h or "REVIEW" in h)
                    ),
                    None,
                )
                col_insp = ins_i
                break

        if hdr_idx is None:
            continue

        # Aggregate rows by (task_name_key, job_id, sf, ef) so all sub-row assignees merge cleanly
        seg_map: Dict[Tuple[str, str, int, int], DistributionJobRecord] = {}
        for idx, r in enumerate(grid[hdr_idx + 1:], start=hdr_idx + 2):
            raw_tk = r[col_task] if col_task < len(r) else None
            raw_url = r[col_url] if col_url < len(r) else None
            raw_fr = r[col_frame] if col_frame < len(r) else None
            raw_nm = r[col_name] if col_name < len(r) else None

            url_s = str(raw_url).strip() if raw_url is not None else ""
            fr_s = str(raw_fr).strip() if raw_fr is not None else ""
            if not url_s or not fr_s:
                continue

            jid = _extract_job_id(url_s)
            if not jid:
                m_tail = re.search(r"/(\d+)\s*$", url_s)
                if m_tail:
                    jid = m_tail.group(1)
            if not jid:
                continue

            m_fr = re.search(r"(\d+)\s*[-~–—]\s*(\d+)", fr_s)
            if not m_fr:
                continue
            sf, ef = int(m_fr.group(1)), int(m_fr.group(2))
            if sf > ef:
                sf, ef = ef, sf

            tk_s = str(raw_tk).strip() if raw_tk is not None else ""
            tk_key = normalize_job_name(tk_s)
            assignee_raw, assignee_keys = _parse_dist_assignees(raw_nm)
            raw_ins = r[col_insp] if (col_insp is not None and col_insp < len(r)) else None
            reviewer_raw, reviewer_keys = _parse_dist_assignees(raw_ins)

            seg_key = (tk_key, jid, sf, ef)
            if seg_key not in seg_map:
                rec = DistributionJobRecord(
                    sheet_name=sname,
                    row_num=idx,
                    task_name=tk_s,
                    task_name_key=tk_key,
                    job_url=url_s,
                    job_id=jid,
                    start_frame=sf,
                    end_frame=ef,
                    assignee_raw=assignee_raw,
                    assignee_keys=assignee_keys,
                    cvat_task_id=_extract_cvat_task_id(url_s),
                    reviewer_raw=reviewer_raw,
                    reviewer_keys=reviewer_keys,
                )
                seg_map[seg_key] = rec
                records.append(rec)
            else:
                rec = seg_map[seg_key]
                if assignee_keys:
                    merged_keys = list(rec.assignee_keys)
                    for k in assignee_keys:
                        if k not in merged_keys:
                            merged_keys.append(k)
                    rec.assignee_keys = tuple(merged_keys)
                if assignee_raw and assignee_raw not in rec.assignee_raw:
                    rec.assignee_raw = (
                        f"{rec.assignee_raw}; {assignee_raw}" if rec.assignee_raw else assignee_raw
                    )
                if reviewer_keys:
                    merged_rk = list(rec.reviewer_keys)
                    for k in reviewer_keys:
                        if k not in merged_rk:
                            merged_rk.append(k)
                    rec.reviewer_keys = tuple(merged_rk)
                if reviewer_raw and reviewer_raw not in rec.reviewer_raw:
                    rec.reviewer_raw = (
                        f"{rec.reviewer_raw}; {reviewer_raw}" if rec.reviewer_raw else reviewer_raw
                    )

    if owb is not None:
        owb.close()
    return records, warnings


def load_dataset(
    worklog_path: str,
    rework_path: str,
    progress_cb=None,
    distribution_path: str = "",
    use_cache: bool = True,
) -> LoadedDataset:
    wl_sig = _file_cache_sig(worklog_path) if worklog_path else None
    rw_sig = _file_cache_sig(rework_path) if rework_path else None
    dist_exists = bool(distribution_path and os.path.isfile(distribution_path))
    dist_sig = _file_cache_sig(distribution_path) if dist_exists else None

    full_cache_key = (CACHE_SCHEMA_VERSION, wl_sig, rw_sig, dist_sig)
    full_cache_path = _cache_file_path("dataset", full_cache_key)

    if use_cache and (wl_sig is not None or rw_sig is not None):
        cached_ds = _read_pickle_cache(full_cache_path, full_cache_key)
        if isinstance(cached_ds, LoadedDataset):
            cached_ds.worklog_path = worklog_path
            cached_ds.rework_path = rework_path
            cached_ds.distribution_path = distribution_path
            if progress_cb:
                progress_cb(100, "Hoàn tất tải dữ liệu (từ bộ nhớ đệm)!")
            return cached_ds

    ds = LoadedDataset(
        worklog_path=worklog_path,
        rework_path=rework_path,
        distribution_path=distribution_path,
    )

    if worklog_path:
        wl_parsed = None
        wl_cache_path = _cache_file_path("wl", wl_sig) if (use_cache and wl_sig is not None) else ""
        if wl_cache_path:
            wl_parsed = _read_pickle_cache(wl_cache_path, wl_sig)
            if wl_parsed is not None and progress_cb:
                progress_cb(60, "Đã nạp nhanh Work_log từ bộ nhớ đệm...")
        if wl_parsed is None:
            wl_parsed = parse_worklog(worklog_path, progress_cb=progress_cb)
            if wl_cache_path:
                _write_pickle_cache(wl_cache_path, wl_sig, wl_parsed)
        wl_daily, wl_blocks, wl_notes, wl_warn, rev_daily, rev_blocks, rev_notes = wl_parsed
        ds.worklog_daily = wl_daily
        ds.worklog_blocks = wl_blocks
        ds.worklog_notes = wl_notes
        ds.reviewer_worklog_daily = rev_daily
        ds.reviewer_worklog_blocks = rev_blocks
        ds.reviewer_worklog_notes = rev_notes
        ds.warnings.extend(wl_warn)

    if rework_path:
        rw_parsed = None
        rw_cache_path = _cache_file_path("rw", rw_sig) if (use_cache and rw_sig is not None) else ""
        if rw_cache_path:
            rw_parsed = _read_pickle_cache(rw_cache_path, rw_sig)
            if rw_parsed is not None and progress_cb:
                progress_cb(90, "Đã nạp nhanh Inspection & Rework từ bộ nhớ đệm...")
        if rw_parsed is None:
            rw_parsed = parse_rework(rework_path, progress_cb=progress_cb)
            if rw_cache_path:
                _write_pickle_cache(rw_cache_path, rw_sig, rw_parsed)
        rw_recs, rw_warn = rw_parsed
        ds.rework_records = rw_recs
        ds.warnings.extend(rw_warn)

    if dist_exists:
        try:
            dist_parsed = None
            dist_cache_path = _cache_file_path("dist", dist_sig) if (use_cache and dist_sig is not None) else ""
            if dist_cache_path:
                dist_parsed = _read_pickle_cache(dist_cache_path, dist_sig)
            if dist_parsed is None:
                dist_parsed = parse_distribution(distribution_path, progress_cb=progress_cb)
                if dist_cache_path:
                    _write_pickle_cache(dist_cache_path, dist_sig, dist_parsed)
            dist_jobs, dist_warn = dist_parsed
            ds.distribution_jobs = dist_jobs
            ds.warnings.extend(dist_warn)
        except Exception as exc:
            ds.warnings.append(f"Không đọc được Distribution Sheet: {exc}")

    _resolve_missing_rework_tasks(ds.rework_records, ds.worklog_blocks)

    # Determine global max date and last active date per person to exclude inactive/old (~1 year) accounts
    all_dates: List[datetime.date] = []
    last_active_by_ann: Dict[str, datetime.date] = {}

    for r in ds.worklog_daily:
        if r.frames > 0 or r.work_time > 0 or r.bbox > 0:
            all_dates.append(r.date)
            prev = last_active_by_ann.get(r.annotator_key)
            if prev is None or r.date > prev:
                last_active_by_ann[r.annotator_key] = r.date

    for r in ds.rework_records:
        dt = r.date_work or r.date_inspect
        if dt and (r.frames > 0 or r.bbox > 0):
            all_dates.append(dt)
            prev = last_active_by_ann.get(r.worker_key)
            if prev is None or dt > prev:
                last_active_by_ann[r.worker_key] = dt

    if all_dates:
        ds.min_date = min(all_dates)
        ds.max_date = max(all_dates)

    # Filter out people who have no data or whose last activity was > 60 days before max_date (or ~1 year old)
    cutoff_date = (ds.max_date - datetime.timedelta(days=60)) if ds.max_date else datetime.date(2026, 9, 1)
    active_keys = {
        k for k, last_dt in last_active_by_ann.items()
        if k not in INACTIVE_ANNOTATOR_KEYS and last_dt >= cutoff_date
    }

    ds.worklog_daily = [r for r in ds.worklog_daily if r.annotator_key in active_keys]
    ds.worklog_blocks = [b for b in ds.worklog_blocks if b.annotator_key in active_keys]
    ds.worklog_notes = [n for n in ds.worklog_notes if n.annotator_key in active_keys]
    ds.rework_records = [r for r in ds.rework_records if r.worker_key in active_keys]

    ann_map: Dict[str, str] = {}
    task_set = set()
    for r in ds.worklog_daily:
        ann_map[r.annotator_key] = r.annotator_display
        if r.task and (r.frames > 0 or r.work_time > 0 or r.bbox > 0):
            task_set.add(r.task)
    for r in ds.rework_records:
        if r.worker_key not in ann_map:
            ann_map[r.worker_key] = r.worker_display
        if r.task and (r.frames > 0 or r.bbox > 0):
            task_set.add(r.task)

    ds.annotators = dict(sorted(ann_map.items(), key=lambda kv: kv[1]))
    ds.tasks = sorted(task_set)

    if use_cache and (wl_sig is not None or rw_sig is not None):
        _write_pickle_cache(full_cache_path, full_cache_key, ds)

    if progress_cb:
        progress_cb(100, "Hoàn tất tải dữ liệu!")
    return ds


@dataclass
class DailyDiffRecord:
    date: datetime.date                        # Work_log date (or Rework date if missing in WL)
    task: str
    annotator_key: str
    annotator: str
    wl_frames: float
    rw_frames: float
    wl_bbox: float
    rw_bbox: float
    wl_cells: str = ""
    rw_rows: str = ""
    reason: str = ""
    kind: str = "mismatch"                     # "mismatch" or "pending_rework"
    rw_date: Optional[datetime.date] = None    # Review/Inspect date in Rework (may differ from WL date)
    job_id: str = ""
    wl_range: str = ""                         # e.g. "5899~5999"
    rw_range: str = ""                         # e.g. "5900~5999"
    inspectors: Tuple[str, ...] = ()

    @property
    def diff_frame(self) -> float:
        return self.wl_frames - self.rw_frames

    @property
    def diff_bbox(self) -> float:
        return self.wl_bbox - self.rw_bbox

    @property
    def is_pending(self) -> bool:
        return self.kind == "pending_rework"

    @property
    def is_task_name_mismatch(self) -> bool:
        return (not self.is_pending) and ("Sai Task" in self.reason)

    @property
    def is_job_id_mismatch(self) -> bool:
        return (not self.is_pending) and any(
            k in self.reason for k in ("Sai ID Job", "Lệch ID Job", "Sai Task & ID Job", "Sai Task/ID Job")
        )

    @property
    def is_dist_frame_mismatch(self) -> bool:
        return (not self.is_pending) and ("Sai Frame" in self.reason)

    @property
    def is_missing_bbox(self) -> bool:
        return self.is_pending and (
            (self.wl_bbox > 0 and self.rw_bbox <= 0 and self.rw_frames > 0)
            or (self.rw_bbox > 0 and self.wl_bbox <= 0 and self.wl_frames > 0)
        )

    @property
    def is_task_name_mismatch(self) -> bool:
        return (not self.is_pending) and ("Sai Task" in self.reason)

    @property
    def is_job_id_mismatch(self) -> bool:
        return (not self.is_pending) and any(
            k in self.reason for k in ("Sai ID Job", "Lệch ID Job", "Sai Task & ID Job", "Sai Task/ID Job")
        )

    @property
    def is_dist_frame_mismatch(self) -> bool:
        return (not self.is_pending) and ("Sai Frame" in self.reason)

    @property
    def frame_range_display(self) -> str:
        if self.wl_range and self.rw_range:
            if self.wl_range == self.rw_range:
                return self.wl_range
            return f"Work Log:{self.wl_range} ≠ Review:{self.rw_range}"
        return self.wl_range or self.rw_range or "—"


@dataclass
class AggregatedRow:
    task: str
    annotator_key: str
    annotator: str
    work_load: float
    work_bbox: float
    work_time: float
    err_first: float
    err_second: float
    err_first_bbox: float = 0.0
    err_second_bbox: float = 0.0
    # Audit fields (always computed from BOTH files so we can highlight mismatches)
    wl_frames: float = 0.0
    wl_bbox: float = 0.0
    rw_frames: float = 0.0
    rw_bbox: float = 0.0
    note_count: int = 0
    daily_diffs: List[DailyDiffRecord] = field(default_factory=list)

    @property
    def is_reviewer(self) -> bool:
        return self.annotator_key in FIRST_REVIEWER_KEYS or self.task.endswith("_REW")

    @property
    def role_label(self) -> str:
        return "Inspector Lần 1" if self.is_reviewer else "Worker"

    @property
    def frame_per_hour(self) -> float:
        return self.work_load / self.work_time if self.work_time > 0 else 0.0

    @property
    def bbox_per_hour(self) -> float:
        return self.work_bbox / self.work_time if self.work_time > 0 else 0.0

    @property
    def total_err_frame(self) -> float:
        """
        Reviewer Lần 1: PANGYO FEEDBACK FRAME only (err_second).
        Worker: 1st Review ISSUE FRAME + PANGYO FEEDBACK FRAME (err_first + err_second).
        """
        return self.err_second if self.is_reviewer else (self.err_first + self.err_second)

    @property
    def total_err_bbox(self) -> float:
        """
        Reviewer Lần 1: PANGYO FEEDBACK BBOX only (err_second_bbox).
        Worker: 1st Review ISSUE BBOX + PANGYO FEEDBACK BBOX (err_first_bbox + err_second_bbox).
        """
        return self.err_second_bbox if self.is_reviewer else (self.err_first_bbox + self.err_second_bbox)

    @property
    def first_err_rate(self) -> float:
        return (self.err_first / self.work_load * 100.0) if self.work_load > 0 else 0.0

    @property
    def second_err_rate(self) -> float:
        return (self.err_second / self.work_load * 100.0) if self.work_load > 0 else 0.0

    @property
    def total_err_rate(self) -> float:
        return (self.total_err_frame / self.work_load * 100.0) if self.work_load > 0 else 0.0

    @property
    def total_err_bbox_rate(self) -> float:
        return (self.total_err_bbox / self.work_bbox * 100.0) if self.work_bbox > 0 else 0.0

    @property
    def diff_frame(self) -> float:
        return self.wl_frames - self.rw_frames

    @property
    def diff_bbox(self) -> float:
        return self.wl_bbox - self.rw_bbox

    @property
    def real_diffs(self) -> List[DailyDiffRecord]:
        return [d for d in self.daily_diffs if d.kind == "mismatch"]

    @property
    def pending_diffs(self) -> List[DailyDiffRecord]:
        return [d for d in self.daily_diffs if d.kind == "pending_rework"]

    @property
    def mismatch_dates(self) -> List[datetime.date]:
        return sorted({d.date for d in self.real_diffs})

    @property
    def pending_dates(self) -> List[datetime.date]:
        return sorted({d.date for d in self.pending_diffs})

    @property
    def mismatch_dates_str(self) -> str:
        dates = self.mismatch_dates
        return ", ".join(d.strftime("%m/%d") for d in dates) if dates else ""

    @property
    def pending_dates_str(self) -> str:
        dates = self.pending_dates
        return ", ".join(d.strftime("%m/%d") for d in dates) if dates else ""

    @property
    def status_dates_summary(self) -> str:
        parts = []
        if self.mismatch_dates:
            parts.append(f"Không khớp: {self.mismatch_dates_str}")
        no_rw_dates = sorted({d.date for d in self.pending_diffs if not d.is_missing_bbox})
        miss_bb_dates = sorted({d.date for d in self.pending_diffs if d.is_missing_bbox})
        if no_rw_dates:
            parts.append("Chưa có Review: " + ", ".join(d.strftime("%m/%d") for d in no_rw_dates))
        if miss_bb_dates:
            parts.append("Chưa nhập BBOX: " + ", ".join(d.strftime("%m/%d") for d in miss_bb_dates))
        return " | ".join(parts)

    @property
    def has_mismatch(self) -> bool:
        """True ONLY when both files have data (or Rework has extra data) and values disagree."""
        return len(self.real_diffs) > 0

    @property
    def has_pending(self) -> bool:
        """True when Work_log has data on one or more days not yet entered in Rework."""
        return len(self.pending_diffs) > 0

    @property
    def status_kind(self) -> str:
        if self.has_mismatch:
            return "mismatch"
        if self.has_pending:
            return "pending"
        return "ok"


@dataclass
class TaskSummary:
    task: str
    rows: List[AggregatedRow]
    total_work_load: float
    total_work_bbox: float
    total_work_time: float
    total_err_first: float
    total_err_second: float
    total_err_first_bbox: float = 0.0
    total_err_second_bbox: float = 0.0

    @property
    def total_err_frame(self) -> float:
        return sum(r.total_err_frame for r in self.rows)

    @property
    def total_err_bbox(self) -> float:
        return sum(r.total_err_bbox for r in self.rows)

    @property
    def avg_frame_per_hour(self) -> float:
        return self.total_work_load / self.total_work_time if self.total_work_time > 0 else 0.0

    @property
    def avg_bbox_per_hour(self) -> float:
        return self.total_work_bbox / self.total_work_time if self.total_work_time > 0 else 0.0

    @property
    def total_task_err_rate(self) -> float:
        return (self.total_err_frame / self.total_work_load * 100.0) if self.total_work_load > 0 else 0.0

    @property
    def total_task_err_bbox_rate(self) -> float:
        return (self.total_err_bbox / self.total_work_bbox * 100.0) if self.total_work_bbox > 0 else 0.0


@dataclass
class InspectorWorkerRow:
    inspector_key: str
    inspector: str
    annotator_key: str
    annotator: str
    work_load: float
    work_bbox: float
    work_time: float
    err_first: float
    err_second: float
    err_first_bbox: float = 0.0
    err_second_bbox: float = 0.0


@dataclass
class InspectorSummary:
    inspector_key: str
    inspector: str
    rows: List[InspectorWorkerRow]
    total_work_load: float
    total_work_bbox: float
    total_work_time: float
    total_err_first: float
    total_err_second: float
    total_err_first_bbox: float = 0.0
    total_err_second_bbox: float = 0.0

    @property
    def frame_per_hour(self) -> float:
        return self.total_work_load / self.total_work_time if self.total_work_time > 0 else 0.0

    @property
    def bbox_per_hour(self) -> float:
        return self.total_work_bbox / self.total_work_time if self.total_work_time > 0 else 0.0

    @property
    def err_rate_frame(self) -> float:
        """Reviewer Error Rate (By Frame): PANGYO FEEDBACK FRAME / Work Load * 100."""
        return (self.total_err_second / self.total_work_load * 100.0) if self.total_work_load > 0 else 0.0

    @property
    def err_rate_bbox(self) -> float:
        """Reviewer Error Rate (By BBOX): PANGYO FEEDBACK BBOX / Work BBOX * 100."""
        return (self.total_err_second_bbox / self.total_work_bbox * 100.0) if self.total_work_bbox > 0 else 0.0

    @property
    def first_inspector_recall(self) -> float:
        """First Inspector Recall (By Frame): First Insp Err / (First Insp Err + Second Insp Err) * 100."""
        denom = self.total_err_first + self.total_err_second
        return (self.total_err_first / denom * 100.0) if denom > 0 else 100.0


@dataclass
class ReviewerDiffRecord:
    date: datetime.date
    rw_date: Optional[datetime.date]
    inspector_key: str
    inspector: str
    annotator: str
    task: str
    job_id: str = ""
    wl_range: str = ""
    rw_range: str = ""
    ann_range: str = ""
    wl_frames: float = 0.0
    rw_frames: float = 0.0
    ann_frames: float = 0.0
    wl_bbox: float = 0.0
    rw_bbox: float = 0.0
    ann_bbox: float = 0.0
    wl_cells: str = ""
    rw_rows: str = ""
    ann_cells: str = ""
    reason: str = ""
    kind: str = "mismatch"  # "mismatch" or "pending_rework"

    @property
    def is_pending(self) -> bool:
        return self.kind == "pending_rework"

    @property
    def is_task_name_mismatch(self) -> bool:
        return (not self.is_pending) and ("Sai Task" in self.reason)

    @property
    def is_job_id_mismatch(self) -> bool:
        return (not self.is_pending) and any(
            k in self.reason for k in ("Sai ID Job", "Lệch ID Job", "Sai Task & ID Job", "Sai Task/ID Job")
        )

    @property
    def is_dist_frame_mismatch(self) -> bool:
        return (not self.is_pending) and ("Sai Frame" in self.reason)

    @property
    def frame_range_display(self) -> str:
        parts = []
        if self.wl_range:
            parts.append(f"WL Inspector: {self.wl_range}")
        if self.rw_range and self.rw_range != self.wl_range:
            parts.append(f"RW:{self.rw_range}")
        if self.ann_range and self.ann_range != self.wl_range:
            parts.append(f"Ann:{self.ann_range}")
        return " | ".join(parts) if parts else "—"


@dataclass
class ReviewerAuditSummaryRow:
    task: str
    inspector_key: str
    inspector: str
    wl_frames: float = 0.0
    rw_frames: float = 0.0
    wl_bbox: float = 0.0
    rw_bbox: float = 0.0
    wl_time: float = 0.0
    rw_time: float = 0.0
    ann_frames: float = 0.0
    ann_bbox: float = 0.0
    note_count: int = 0
    daily_diffs: List[ReviewerDiffRecord] = field(default_factory=list)

    @property
    def diff_frame(self) -> float:
        return self.wl_frames - self.rw_frames

    @property
    def diff_bbox(self) -> float:
        return self.wl_bbox - self.rw_bbox

    @property
    def diff_time(self) -> float:
        return self.wl_time - self.rw_time

    @property
    def real_diffs(self) -> List[ReviewerDiffRecord]:
        return [d for d in self.daily_diffs if d.kind == "mismatch"]

    @property
    def pending_diffs(self) -> List[ReviewerDiffRecord]:
        return [d for d in self.daily_diffs if d.kind == "pending_rework"]

    @property
    def status_kind(self) -> str:
        if self.real_diffs:
            return "mismatch"
        if self.pending_diffs:
            return "pending"
        return "ok"

    @property
    def status_dates_summary(self) -> str:
        parts = []
        m_dates = sorted({d.date for d in self.real_diffs})
        p_dates = sorted({d.date for d in self.pending_diffs})
        if m_dates:
            parts.append("Không khớp: " + ", ".join(d.strftime("%m/%d") for d in m_dates))
        if p_dates:
            parts.append("Chưa có Review: " + ", ".join(d.strftime("%m/%d") for d in p_dates))
        return " | ".join(parts)


@dataclass
class ReportResult:
    start_date: datetime.date
    end_date: datetime.date
    source_mode: str                  # "rework" or "worklog"
    rework_date_mode: str             # "col_v" or "col_a"
    task_groups: List[TaskSummary]    # Template 1 (Grouped by TASK)
    annotator_rows: List[AggregatedRow]  # Template 2 (Sorted by Annotator A-Z)
    all_rows: List[AggregatedRow]     # Raw (Annotator, Task) rows for Audit tab
    filtered_notes: List[WorklogNoteRecord]
    daily_diffs: List[DailyDiffRecord] = field(default_factory=list)
    inspector_groups: List[InspectorSummary] = field(default_factory=list)
    reviewer_audit_rows: List[ReviewerAuditSummaryRow] = field(default_factory=list)
    reviewer_daily_diffs: List[ReviewerDiffRecord] = field(default_factory=list)
    reviewer_notes: List[WorklogNoteRecord] = field(default_factory=list)


def _classify_daily_diff(wl_fr: float, rw_fr: float, wl_bb: float, rw_bb: float) -> Tuple[str, str]:
    """
    Return (kind, reason) where kind is 'pending_rework', 'mismatch', or 'ok'.
    BBOX is only considered mismatched when BOTH Work Log and Review have BBOX data (> 0)
    and the values disagree. If either side has no BBOX entered (0 / blank), it is NOT a
    BBOX error.
    """
    has_wl = (wl_fr > 0 or wl_bb > 0)
    has_rw = (rw_fr > 0 or rw_bb > 0)
    if has_wl and not has_rw:
        return "pending_rework", "Chưa có data bên Review"
    if has_rw and not has_wl:
        return "mismatch", "Có ở Review, thiếu bên Work Log"

    diff_f = abs(wl_fr - rw_fr) > 1e-6
    has_wl_bb = wl_bb > 0
    has_rw_bb = rw_bb > 0
    diff_b = has_wl_bb and has_rw_bb and (abs(wl_bb - rw_bb) > 1e-6)
    missing_rw_bb = has_wl_bb and not has_rw_bb
    missing_wl_bb = has_rw_bb and not has_wl_bb

    if diff_f and diff_b:
        return "mismatch", "Lệch cả Frame & BBOX"
    if diff_f:
        if missing_rw_bb:
            return "mismatch", "Lệch Frame (chưa nhập BBOX bên Review)"
        if missing_wl_bb:
            return "mismatch", "Lệch Frame (chưa nhập BBOX bên Work Log)"
        return "mismatch", "Khớp BBOX, lệch Frame"
    if diff_b:
        return "mismatch", "Khớp Frame, lệch BBOX (kiểm tra Note)"
    if missing_rw_bb:
        return "pending_rework", "Chưa nhập BBOX bên Review"
    if missing_wl_bb:
        return "pending_rework", "Chưa nhập BBOX bên Work Log"
    return "ok", ""


def _format_rw_locs(recs: List[ReworkRecord]) -> str:
    by_sheet = defaultdict(list)
    for r in recs:
        short_s = r.sheet_name.split("(")[0].strip() or r.sheet_name
        by_sheet[short_s].append(r.row_num)
    parts = []
    for s, nums in by_sheet.items():
        rnums = ",".join(f"R{n}" for n in sorted(set(nums))[:5])
        if len(nums) > 5:
            rnums += "..."
        parts.append(f"{s}!{rnums}")
    return "; ".join(parts)


_TASK_MODE_PREFIXES = ("OD_", "PFE_", "SSEG_", "ANPR_", "PPE_", "DPM_")


def _clean_job_name(name: str) -> str:
    """Normalize a Task/Job Name after stripping all parenthetical hints across lines."""
    txt = re.sub(r"\([^)]*\)", "", str(name or ""))
    return normalize_job_name(txt)


def _display_job_name(name: str) -> str:
    """Format a Task/Job Name cleanly for audit messages (strip parenthetical frame hints)."""
    raw = str(name or "").strip()
    if not raw:
        return ""
    stripped = re.sub(r"\([^)]*\)", "", raw)
    cleaned = " ".join(part.strip() for part in stripped.splitlines() if part.strip())
    if cleaned:
        return cleaned
    return next((part.strip() for part in raw.splitlines() if part.strip()), raw)


def _task_names_match(wb_job_name: str, dist_task_name: str) -> bool:
    """Compare Work_log job_name against Distribution task_name strictly (no loose substring match)."""
    ca = _clean_job_name(wb_job_name)
    cb = _clean_job_name(dist_task_name)
    if not ca or not cb:
        return True
    if ca == cb:
        return True
    for pfx in _TASK_MODE_PREFIXES:
        if ca.startswith(pfx) and ca[len(pfx):] == cb:
            return True
    return False


def _merge_intervals(intervals: List[Tuple[int, int]]) -> List[Tuple[int, int]]:
    if not intervals:
        return []
    pts = sorted((min(a, b), max(a, b)) for a, b in intervals)
    merged: List[Tuple[int, int]] = [pts[0]]
    for a, b in pts[1:]:
        prev_a, prev_b = merged[-1]
        if a <= prev_b + 1:
            merged[-1] = (prev_a, max(prev_b, b))
        else:
            merged.append((a, b))
    return merged


def _intervals_frame_count(intervals: List[Tuple[int, int]]) -> int:
    return sum(b - a + 1 for a, b in intervals)


def _parse_person_frame_subranges(
    raw_str: str, person_key: str, job_sf: int, job_ef: int
) -> List[Tuple[int, int]]:
    """
    Parse assigned frame sub-ranges for `person_key` inside a Distribution NAME/INSPECTION cell.
    Falls back to the full [(job_sf, job_ef)] whenever a matching entry has no range or a typo range.
    """
    if not raw_str or not person_key:
        return [(job_sf, job_ef)]
    tokens = re.split(r"[;,\n/]+", str(raw_str))
    found: List[Tuple[int, int]] = []
    matched_any = False
    for tok in tokens:
        t = tok.strip()
        if not t:
            continue
        paren_matches = re.findall(r"\(([^)]*)\)", t)
        lead = re.sub(r"\([^)]*\)", " ", t)
        lead = re.sub(r"(?<![A-Za-z0-9._])\d+\s*[-~–—]?\s*\d*\b", " ", lead).strip()
        if normalize_annotator_key(lead) != person_key:
            continue
        matched_any = True
        if not paren_matches:
            return [(job_sf, job_ef)]
        for pm in paren_matches:
            pm_s = pm.strip()
            m_both = re.fullmatch(r"(\d+)\s*[-~–—]+\s*(\d+)", pm_s)
            m_right = re.fullmatch(r"(\d+)\s*[-~–—]+", pm_s)
            m_left = re.fullmatch(r"[-~–—]+\s*(\d+)", pm_s)
            m_one = re.fullmatch(r"(\d+)", pm_s)
            if m_both:
                a, b = int(m_both.group(1)), int(m_both.group(2))
            elif m_right:
                a, b = int(m_right.group(1)), job_ef
            elif m_left:
                a, b = job_sf, int(m_left.group(1))
            elif m_one:
                a = b = int(m_one.group(1))
            else:
                return [(job_sf, job_ef)]
            if a > b or a < job_sf or b > job_ef:
                return [(job_sf, job_ef)]
            found.append((a, b))
    if not matched_any or not found:
        return [(job_sf, job_ef)]
    return _merge_intervals(found)


def _seg_range(segs: List[DistributionJobRecord]) -> str:
    return f"{min(s.start_frame for s in segs)}~{max(s.end_frame for s in segs)}"


def _segs_cover(segs: List[DistributionJobRecord], sf: int, ef: int) -> bool:
    return bool(segs) and min(s.start_frame for s in segs) <= sf and ef <= max(s.end_frame for s in segs)


def _is_same_block(b: WorklogBlockRecord, exclude_blk: Optional[WorklogBlockRecord]) -> bool:
    if exclude_blk is None:
        return False
    return b is exclude_blk or (
        b.sheet_name == exclude_blk.sheet_name
        and b.cell_ref == exclude_blk.cell_ref
        and b.date == exclude_blk.date
    )


def _intersect_intervals(
    a_list: List[Tuple[int, int]], b_list: List[Tuple[int, int]]
) -> List[Tuple[int, int]]:
    res: List[Tuple[int, int]] = []
    for a1, a2 in a_list:
        for b1, b2 in b_list:
            lo = max(a1, b1)
            hi = min(a2, b2)
            if lo <= hi:
                res.append((lo, hi))
    return _merge_intervals(res)


def _job_worklog_coverage(
    job_segs: List[DistributionJobRecord],
    job_id: str,
    person_key: str,
    person_blocks: List[WorklogBlockRecord],
    all_role_blocks: List[WorklogBlockRecord],
    exclude_blk: Optional[WorklogBlockRecord],
    is_reviewer: bool,
) -> Tuple[int, int, int]:
    """
    Compute (person_logged, remaining, target_total) for `job_id` in Work_log history
    excluding `exclude_blk`. `remaining` is min(person_remaining, global_remaining).
    """
    job_sf = min(s.start_frame for s in job_segs)
    job_ef = max(s.end_frame for s in job_segs)

    target_raw: List[Tuple[int, int]] = []
    for s in job_segs:
        raw_field = s.reviewer_raw if is_reviewer else s.assignee_raw
        keys_field = s.reviewer_keys if is_reviewer else s.assignee_keys
        if person_key and person_key in keys_field:
            target_raw.extend(_parse_person_frame_subranges(raw_field, person_key, s.start_frame, s.end_frame))
    target_intervals = _merge_intervals(target_raw) if target_raw else [(job_sf, job_ef)]
    target_total = _intervals_frame_count(target_intervals)

    person_raw: List[Tuple[int, int]] = []
    for b in person_blocks:
        if _is_same_block(b, exclude_blk) or b.job_id != job_id:
            continue
        if b.start_frame is None or b.end_frame is None:
            continue
        bsf, bef = min(b.start_frame, b.end_frame), max(b.start_frame, b.end_frame)
        lo, hi = max(bsf, job_sf), min(bef, job_ef)
        if lo <= hi:
            person_raw.append((lo, hi))
    person_clipped = _intersect_intervals(_merge_intervals(person_raw), target_intervals)
    person_logged = _intervals_frame_count(person_clipped)
    person_remaining = max(0, target_total - person_logged)

    global_raw: List[Tuple[int, int]] = []
    for b in all_role_blocks:
        if _is_same_block(b, exclude_blk) or b.job_id != job_id:
            continue
        if b.start_frame is None or b.end_frame is None:
            continue
        bsf, bef = min(b.start_frame, b.end_frame), max(b.start_frame, b.end_frame)
        lo, hi = max(bsf, job_sf), min(bef, job_ef)
        if lo <= hi:
            global_raw.append((lo, hi))
    global_merged = _merge_intervals(global_raw)
    global_total = job_ef - job_sf + 1
    global_remaining = max(0, global_total - _intervals_frame_count(global_merged))

    return person_logged, min(person_remaining, global_remaining), target_total


def _range_already_logged_on_job(
    job_id: str,
    sf: int,
    ef: int,
    person_blocks: List[WorklogBlockRecord],
    exclude_blk: Optional[WorklogBlockRecord],
) -> bool:
    for b in person_blocks:
        if _is_same_block(b, exclude_blk) or b.job_id != job_id:
            continue
        if b.start_frame is None or b.end_frame is None:
            continue
        bsf, bef = min(b.start_frame, b.end_frame), max(b.start_frame, b.end_frame)
        if max(sf, bsf) <= min(ef, bef):
            return True
    return False


class _DistributionIndex:
    """Task-scoped Distribution Sheet index that never merges duplicate Job IDs across tasks/servers."""

    def __init__(self, jobs: List[DistributionJobRecord]):
        self.jobs = jobs
        self.by_sheet: Dict[str, List[DistributionJobRecord]] = defaultdict(list)
        self.by_sheet_tn: Dict[Tuple[str, str], List[DistributionJobRecord]] = defaultdict(list)
        self.by_tn: Dict[str, List[DistributionJobRecord]] = defaultdict(list)
        self.by_jid: Dict[str, List[DistributionJobRecord]] = defaultdict(list)
        for dj in jobs:
            sh = str(dj.sheet_name).strip().upper()
            self.by_sheet[sh].append(dj)
            if dj.task_name_key:
                self.by_sheet_tn[(sh, dj.task_name_key)].append(dj)
                self.by_tn[dj.task_name_key].append(dj)
            if dj.job_id:
                self.by_jid[dj.job_id].append(dj)

    def mode_sheets(self, base_task: str) -> List[str]:
        bt = strip_rew_suffix(base_task)
        if bt in self.by_sheet:
            sheets = [bt]
            if bt == "OD":
                for extra in ("OD_V1.2", "OD_V2.2"):
                    if extra in self.by_sheet:
                        sheets.append(extra)
            elif bt == "PPE" and "CPPE" in self.by_sheet:
                sheets.append("CPPE")
            return sheets
        if "_" in bt:
            prefix = bt.split("_", 1)[0]
            if prefix in self.by_sheet:
                return [prefix]
        return []

    def mode_family(self, base_task: str) -> str:
        sheets = self.mode_sheets(base_task)
        if sheets:
            return sheets[0]
        return strip_rew_suffix(base_task)

    def mode_segments(self, base_task: str) -> List[DistributionJobRecord]:
        out: List[DistributionJobRecord] = []
        for sh in self.mode_sheets(base_task):
            out.extend(self.by_sheet[sh])
        return out

    @staticmethod
    def group_by_job(segs: List[DistributionJobRecord]) -> List[List[DistributionJobRecord]]:
        groups: Dict[Tuple[str, str, str], List[DistributionJobRecord]] = {}
        for s in segs:
            key = (str(s.sheet_name).strip().upper(), s.cvat_task_id or s.task_name_key, s.job_id)
            groups.setdefault(key, []).append(s)
        return list(groups.values())

    def task_segments_by_name(self, job_name: str, base_task: str) -> List[DistributionJobRecord]:
        tn = _clean_job_name(job_name)
        if not tn:
            return []
        candidates = [tn]
        for pfx in _TASK_MODE_PREFIXES:
            if tn.startswith(pfx):
                candidates.append(tn[len(pfx):])
                break
        sheets = self.mode_sheets(base_task)
        for sh in sheets:
            for cand in candidates:
                hits = self.by_sheet_tn.get((sh, cand))
                if hits:
                    return list(hits)
        for cand in candidates:
            hits = self.by_tn.get(cand)
            if hits:
                return list(hits)
        sub_hits = [k for k in self.by_tn if k in tn or tn in k]
        if len(sub_hits) == 1:
            return list(self.by_tn[sub_hits[0]])
        return []

    def same_task_segments_for_seg(self, seg: DistributionJobRecord) -> List[DistributionJobRecord]:
        sh = str(seg.sheet_name).strip().upper()
        if seg.cvat_task_id:
            return [s for s in self.by_sheet.get(sh, []) if s.cvat_task_id == seg.cvat_task_id]
        return list(self.by_sheet_tn.get((sh, seg.task_name_key), []))

    def job_segments_by_id(
        self,
        job_id: str,
        base_task: str,
        preferred_tn_key: str = "",
        ann_keys: Optional[set] = None,
        insp_keys: Optional[set] = None,
        sf: Optional[int] = None,
        ef: Optional[int] = None,
    ) -> List[DistributionJobRecord]:
        if not job_id:
            return []
        mode_segs = [s for s in self.mode_segments(base_task) if s.job_id == job_id]
        groups = self.group_by_job(mode_segs)
        if not groups:
            all_groups = self.group_by_job(self.by_jid.get(job_id, []))
            if len(all_groups) == 1:
                groups = all_groups
        if not groups:
            return []
        if len(groups) == 1:
            return groups[0]

        def _rank(grp: List[DistributionJobRecord]):
            pref_pen = 0 if (preferred_tn_key and grp[0].task_name_key == preferred_tn_key) else 1
            cov_pen = 0 if (sf is not None and ef is not None and _segs_cover(grp, sf, ef)) else 1
            ann_pen = 0 if (ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)) else 1
            insp_pen = 0 if (insp_keys and any(set(s.reviewer_keys) & insp_keys for s in grp)) else 1
            return (pref_pen, cov_pen, ann_pen, insp_pen, grp[0].row_num)

        return min(groups, key=_rank)


def _format_owner_fallback(
    side_label: str,
    wb_jid: str,
    sf: int,
    ef: int,
    task_lbl: str,
    rec_segs: List[DistributionJobRecord],
    owner_grp: Optional[List[DistributionJobRecord]],
    ann_keys: set,
) -> str:
    rec_is_owner = bool(rec_segs) and bool(ann_keys) and any(set(s.assignee_keys) & ann_keys for s in rec_segs)
    frm_is_owner = bool(owner_grp) and bool(ann_keys) and any(set(s.assignee_keys) & ann_keys for s in owner_grp)
    if rec_segs and owner_grp:
        if rec_is_owner and not frm_is_owner:
            return f"{side_label} · Sai Frame: {sf}~{ef} → Job {wb_jid} ({_seg_range(rec_segs)}) [{task_lbl}]"
        if frm_is_owner and not rec_is_owner:
            return (
                f"{side_label} · Sai ID Job: {wb_jid or '(trống)'} → {owner_grp[0].job_id} "
                f"({_seg_range(owner_grp)}) [{task_lbl}]"
            )
        if rec_is_owner and frm_is_owner:
            return (
                f"{side_label} · Lệch ID/Frame: ID {wb_jid} ({_seg_range(rec_segs)}) "
                f"≠ Frame {owner_grp[0].job_id} ({_seg_range(owner_grp)}) [{task_lbl}]"
            )
        return (
            f"{side_label} · Sai ID Job: {wb_jid or '(trống)'} → {owner_grp[0].job_id} "
            f"({_seg_range(owner_grp)}) [{task_lbl}]"
        )
    if rec_segs:
        return f"{side_label} · Sai Frame: {sf}~{ef} → Job {wb_jid} ({_seg_range(rec_segs)}) [{task_lbl}]"
    if owner_grp:
        return (
            f"{side_label} · Sai ID Job: {wb_jid or '(trống)'} → {owner_grp[0].job_id} "
            f"({_seg_range(owner_grp)}) [{task_lbl}]"
        )
    return f"{side_label} · Frame {sf}~{ef} không thuộc Job nào [{task_lbl}]"


def _diagnose_worklog_dist(
    side_label: str,
    wb: WorklogBlockRecord,
    base_task: str,
    is_reviewer: bool,
    ann_keys: set,
    insp_keys: set,
    matched_rws: List[ReworkRecord],
    matched_anns: List[WorklogBlockRecord],
    person_blocks: List[WorklogBlockRecord],
    all_role_blocks: List[WorklogBlockRecord],
    dist_idx: _DistributionIndex,
) -> str:
    """
    Diagnose Work_log vs Distribution Sheet mismatch using Work_log history (partial-job continuation aware)
    and cross-file evidence (Review / WL Annotator) before ever concluding 'Sai Frame'.
    """
    if not dist_idx.jobs or wb.start_frame is None or wb.end_frame is None:
        return ""
    sf, ef = min(wb.start_frame, wb.end_frame), max(wb.start_frame, wb.end_frame)
    wb_jid = wb.job_id or ""
    raw_tn = _display_job_name(wb.job_name)

    tn_segs = dist_idx.task_segments_by_name(wb.job_name, base_task)
    mode_segs = dist_idx.mode_segments(base_task)
    if tn_segs:
        segs = tn_segs
        rec_segs = [s for s in segs if wb_jid and s.job_id == wb_jid]
    else:
        rec_segs = (
            dist_idx.job_segments_by_id(
                wb_jid, base_task, ann_keys=ann_keys, insp_keys=insp_keys, sf=sf, ef=ef
            )
            if wb_jid
            else []
        )
        segs = dist_idx.same_task_segments_for_seg(rec_segs[0]) if rec_segs else []

    if not segs and not mode_segs:
        return ""

    # Valid check: recorded Job ID exists in resolved task and covers [sf, ef]
    if rec_segs and _segs_cover(rec_segs, sf, ef):
        if raw_tn and rec_segs[0].task_name and not _task_names_match(wb.job_name, rec_segs[0].task_name):
            return f"{side_label} · Sai Task: '{raw_tn}' → '{rec_segs[0].task_name}' (Job {wb_jid})"
        return ""

    # Only Task Name wrong: same Job ID + frame range exists in another task within the same mode
    if wb_jid and not rec_segs:
        other_groups = [
            grp for grp in dist_idx.group_by_job([s for s in mode_segs if s.job_id == wb_jid])
            if _segs_cover(grp, sf, ef)
        ]
        if other_groups:
            other_groups.sort(key=lambda grp: (
                0 if (ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)) else 1,
                0 if (insp_keys and any(set(s.reviewer_keys) & insp_keys for s in grp)) else 1,
                grp[0].row_num,
            ))
            actual_tn = other_groups[0][0].task_name or other_groups[0][0].task_name_key
            return f"{side_label} · Sai Task: '{raw_tn or '(trống)'}' → '{actual_tn}' (Job {wb_jid})"

    # Check Work_log history coverage for recorded Job ID
    if rec_segs:
        person_logged, remaining, _target_total = _job_worklog_coverage(
            rec_segs, wb_jid, wb.annotator_key, person_blocks, all_role_blocks, wb, is_reviewer=is_reviewer
        )
        rec_already_done = remaining == 0
        rec_cannot_fit = person_logged > 0 and wb.frames > remaining
        rec_exhausted = rec_already_done or rec_cannot_fit
    else:
        remaining = 0
        rec_already_done = False
        rec_cannot_fit = False
        rec_exhausted = False

    true_job_segs: Optional[List[DistributionJobRecord]] = None

    # Source 1: Review cross-evidence
    for rw in matched_rws:
        if not rw.job_id or rw.job_id == wb_jid:
            continue
        if rw.start_frame is None or rw.end_frame is None:
            continue
        rw_sf, rw_ef = min(rw.start_frame, rw.end_frame), max(rw.start_frame, rw.end_frame)
        if not (rw_sf <= sf and ef <= rw_ef):
            continue
        pref_tn = _clean_job_name(matched_anns[0].job_name) if matched_anns else _clean_job_name(wb.job_name)
        rw_segs = dist_idx.job_segments_by_id(
            rw.job_id, base_task, preferred_tn_key=pref_tn, ann_keys=ann_keys, insp_keys=insp_keys, sf=sf, ef=ef
        )
        if rw_segs and _segs_cover(rw_segs, sf, ef):
            has_any_assignee = any(s.assignee_keys for s in rw_segs)
            if not ann_keys or not has_any_assignee or any(set(s.assignee_keys) & ann_keys for s in rw_segs):
                true_job_segs = rw_segs
                break

    # Source 2: WL Annotator cross-evidence (Reviewer Audit)
    if true_job_segs is None and matched_anns:
        for ann in matched_anns:
            if ann.job_name and not _task_names_match(wb.job_name, ann.job_name):
                ann_tn_segs = dist_idx.task_segments_by_name(ann.job_name, base_task)
                ann_groups = [
                    grp for grp in dist_idx.group_by_job(ann_tn_segs)
                    if _segs_cover(grp, sf, ef)
                    and not _range_already_logged_on_job(grp[0].job_id, sf, ef, person_blocks, wb)
                ]
                if ann_groups:
                    ann_groups.sort(key=lambda grp: (
                        0 if (ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)) else 1,
                        0 if (insp_keys and any(set(s.reviewer_keys) & insp_keys for s in grp)) else 1,
                        grp[0].row_num,
                    ))
                    true_job_segs = ann_groups[0]
                    break
            elif ann.job_id and ann.job_id != wb_jid:
                ann_segs = dist_idx.job_segments_by_id(
                    ann.job_id, base_task, ann_keys=ann_keys, insp_keys=insp_keys, sf=sf, ef=ef
                )
                if ann_segs and _segs_cover(ann_segs, sf, ef):
                    true_job_segs = ann_segs
                    break

    # Source 3: Same-task and cross-task Distribution search using Work_log history
    if true_job_segs is None and segs:
        same_task_groups = [
            grp for grp in dist_idx.group_by_job(segs)
            if grp[0].job_id != wb_jid
            and _segs_cover(grp, sf, ef)
            and not _range_already_logged_on_job(grp[0].job_id, sf, ef, person_blocks, wb)
        ]
        if same_task_groups:
            same_task_groups.sort(key=lambda grp: (
                0 if (ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)) else 1,
                0 if (insp_keys and any(set(s.reviewer_keys) & insp_keys for s in grp)) else 1,
                grp[0].row_num,
            ))
            owner_grp = same_task_groups[0]
            rec_is_owner = bool(rec_segs) and bool(ann_keys) and any(set(s.assignee_keys) & ann_keys for s in rec_segs)
            if (not rec_segs) or rec_exhausted or not rec_is_owner:
                true_job_segs = owner_grp

    if true_job_segs is None and (rec_exhausted or not rec_segs) and mode_segs:
        tiered: Dict[int, List[List[DistributionJobRecord]]] = defaultdict(list)
        for grp in dist_idx.group_by_job(mode_segs):
            gjid = grp[0].job_id
            if gjid == wb_jid or not _segs_cover(grp, sf, ef):
                continue
            if _range_already_logged_on_job(gjid, sf, ef, person_blocks, wb):
                continue
            ann_match = bool(ann_keys) and any(set(s.assignee_keys) & ann_keys for s in grp)
            insp_match = bool(insp_keys) and any(set(s.reviewer_keys) & insp_keys for s in grp)
            if is_reviewer:
                if ann_match and insp_match:
                    tiered[0].append(grp)
                elif ann_match:
                    tiered[1].append(grp)
                elif not ann_keys and insp_match:
                    has_prior = any(
                        (not _is_same_block(b, wb)) and b.job_id == gjid
                        for b in person_blocks
                    )
                    if not has_prior:
                        tiered[2].append(grp)
            else:
                if ann_match:
                    tiered[0].append(grp)
        for tier in sorted(tiered.keys()):
            if len(tiered[tier]) == 1:
                true_job_segs = tiered[tier][0]
            break

    if true_job_segs is not None:
        true_tn = true_job_segs[0].task_name or true_job_segs[0].task_name_key
        true_jid = true_job_segs[0].job_id
        true_rng = _seg_range(true_job_segs)
        tn_matches = (not raw_tn) or _task_names_match(wb.job_name, true_tn)
        if (not tn_matches) and wb_jid != true_jid:
            return (
                f"{side_label} · Sai Task & ID Job: '{raw_tn}' ({wb_jid or '(trống)'}) "
                f"→ '{true_tn}' ({true_jid}, {true_rng})"
            )
        if (not tn_matches) and wb_jid == true_jid:
            return f"{side_label} · Sai Task: '{raw_tn}' → '{true_tn}' (Job {true_jid})"
        return f"{side_label} · Sai ID Job: {wb_jid or '(trống)'} → {true_jid} ({true_rng}) [{true_tn}]"

    # Guard: never blame Frame when the recorded Job ID is already exhausted in Work_log history
    if rec_exhausted and rec_segs:
        task_lbl = (rec_segs[0].task_name if rec_segs else "") or raw_tn or base_task
        if rec_already_done:
            return (
                f"{side_label} · Sai Task/ID Job: '{raw_tn or task_lbl}' "
                f"(Job {wb_jid}, {_seg_range(rec_segs)}) đã ghi đủ ở Work Log"
            )
        return (
            f"{side_label} · Sai Task/ID Job: '{raw_tn or task_lbl}' "
            f"(Job {wb_jid}, {_seg_range(rec_segs)}) chỉ còn {remaining} frame chưa ghi ở Work Log"
        )

    # Standard same-task fallback
    owner_grp_fb: Optional[List[DistributionJobRecord]] = None
    if segs:
        fb_groups = [grp for grp in dist_idx.group_by_job(segs) if _segs_cover(grp, sf, ef)]
        if not fb_groups:
            fb_groups = [
                grp for grp in dist_idx.group_by_job(segs)
                if min(s.start_frame for s in grp) <= sf <= max(s.end_frame for s in grp)
            ]
        if fb_groups:
            fb_groups.sort(key=lambda grp: (
                0 if grp[0].job_id == wb_jid else 1,
                0 if (ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)) else 1,
                0 if (insp_keys and any(set(s.reviewer_keys) & insp_keys for s in grp)) else 1,
                grp[0].row_num,
            ))
            owner_grp_fb = fb_groups[0]
        task_lbl = segs[0].task_name or raw_tn or base_task
        return _format_owner_fallback(side_label, wb_jid, sf, ef, task_lbl, rec_segs, owner_grp_fb, ann_keys)
    return ""


def _diagnose_review_dist(
    rw: ReworkRecord,
    base_task: str,
    matched_wb: Optional[WorklogBlockRecord],
    worker_blocks: List[WorklogBlockRecord],
    all_worker_blocks: List[WorklogBlockRecord],
    dist_idx: _DistributionIndex,
) -> str:
    """Diagnose a Review record's Job ID / Frame against Distribution Sheet using Work_log history."""
    if not dist_idx.jobs or not rw.job_id or rw.start_frame is None or rw.end_frame is None:
        return ""
    rw_sf, rw_ef = min(rw.start_frame, rw.end_frame), max(rw.start_frame, rw.end_frame)
    ann_keys = {rw.worker_key} if rw.worker_key else set()
    pref_tn = _clean_job_name(matched_wb.job_name) if matched_wb is not None else ""
    rec_segs = dist_idx.job_segments_by_id(
        rw.job_id, base_task, preferred_tn_key=pref_tn, ann_keys=ann_keys, sf=rw_sf, ef=rw_ef
    )
    if rec_segs and _segs_cover(rec_segs, rw_sf, rw_ef):
        return ""

    # Cross-check against matched Work_log block
    if matched_wb is not None and matched_wb.job_id and matched_wb.job_id != rw.job_id:
        wb_tn_segs = dist_idx.task_segments_by_name(matched_wb.job_name, base_task)
        if wb_tn_segs:
            wb_dist = [s for s in wb_tn_segs if s.job_id == matched_wb.job_id]
        else:
            wb_dist = dist_idx.job_segments_by_id(
                matched_wb.job_id, base_task, ann_keys=ann_keys, sf=rw_sf, ef=rw_ef
            )
        if wb_dist and _segs_cover(wb_dist, rw_sf, rw_ef):
            tn = wb_dist[0].task_name or wb_dist[0].task_name_key
            return f"Review · Sai ID Job: {rw.job_id} → {wb_dist[0].job_id} ({_seg_range(wb_dist)}) [{tn}]"

    segs = dist_idx.same_task_segments_for_seg(rec_segs[0]) if rec_segs else []
    mode_segs = dist_idx.mode_segments(base_task)

    if rec_segs:
        person_logged, remaining, _target_total = _job_worklog_coverage(
            rec_segs, rw.job_id, rw.worker_key, worker_blocks, all_worker_blocks, matched_wb, is_reviewer=False
        )
        rec_already_done = remaining == 0
        rec_cannot_fit = person_logged > 0 and rw.frames > remaining
        rec_exhausted = rec_already_done or rec_cannot_fit
    else:
        remaining = 0
        rec_already_done = False
        rec_cannot_fit = False
        rec_exhausted = False

    if rec_exhausted and mode_segs:
        cands = [
            grp for grp in dist_idx.group_by_job(mode_segs)
            if grp[0].job_id != rw.job_id
            and _segs_cover(grp, rw_sf, rw_ef)
            and ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)
            and not _range_already_logged_on_job(grp[0].job_id, rw_sf, rw_ef, worker_blocks, matched_wb)
        ]
        if len(cands) == 1:
            true_segs = cands[0]
            tn = true_segs[0].task_name or true_segs[0].task_name_key
            return f"Review · Sai ID Job: {rw.job_id} → {true_segs[0].job_id} ({_seg_range(true_segs)}) [{tn}]"
        if rec_segs:
            task_lbl = rec_segs[0].task_name or base_task
            if rec_already_done:
                return f"Review · Sai Task/ID Job: '{task_lbl}' (Job {rw.job_id}, {_seg_range(rec_segs)}) đã ghi đủ ở Work Log"
            return (
                f"Review · Sai Task/ID Job: '{task_lbl}' (Job {rw.job_id}, {_seg_range(rec_segs)}) "
                f"chỉ còn {remaining} frame chưa ghi ở Work Log"
            )

    if not segs:
        return ""
    fb_groups = [grp for grp in dist_idx.group_by_job(segs) if _segs_cover(grp, rw_sf, rw_ef)]
    if not fb_groups:
        fb_groups = [
            grp for grp in dist_idx.group_by_job(segs)
            if min(s.start_frame for s in grp) <= rw_sf <= max(s.end_frame for s in grp)
        ]
    owner_grp_fb = None
    if fb_groups:
        fb_groups.sort(key=lambda grp: (
            0 if grp[0].job_id == rw.job_id else 1,
            0 if (ann_keys and any(set(s.assignee_keys) & ann_keys for s in grp)) else 1,
            grp[0].row_num,
        ))
        owner_grp_fb = fb_groups[0]
    task_lbl = segs[0].task_name or base_task
    return _format_owner_fallback("Review", rw.job_id, rw_sf, rw_ef, task_lbl, rec_segs, owner_grp_fb, ann_keys)


def _match_blocks_with_frame_ranges(
    ds: LoadedDataset,
    start_date: datetime.date,
    end_date: datetime.date,
    selected_annotators: Optional[set],
) -> Tuple[Dict[Tuple[str, str], List[DailyDiffRecord]], Dict[Tuple[str, str], List[float]], List[ReworkRecord]]:
    """
    Match Work_log blocks in [start_date, end_date] against ALL Review records by
    (Annotator, Task, Job ID, Start Frame ~ End Frame) + Frames/BBOX without filtering
    by any date column in Inspection_And_Rework.
    Returns (diffs_by_ann_task, rw_agg_all, matched_rw_records).
    """
    diffs_by_ann_task: Dict[Tuple[str, str], List[DailyDiffRecord]] = defaultdict(list)
    rw_agg_all: Dict[Tuple[str, str], List[float]] = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0, 0.0, 0.0])
    matched_rw_ids: set = set()
    matched_rw_records: List[ReworkRecord] = []

    def _consume_rw(key: Tuple[str, str], recs: List[ReworkRecord]):
        for rec in recs:
            if id(rec) not in matched_rw_ids:
                matched_rw_ids.add(id(rec))
                matched_rw_records.append(rec)
                rw_agg_all[key][0] += rec.frames
                rw_agg_all[key][1] += rec.bbox
                rw_agg_all[key][2] += rec.err_first
                rw_agg_all[key][3] += rec.err_second
                rw_agg_all[key][4] += rec.err_first_bbox
                rw_agg_all[key][5] += rec.err_second_bbox

    dist_idx = _DistributionIndex(ds.distribution_jobs)
    # Full worker Work_log history (unfiltered by date or selected_annotators) for coverage checks
    wl_all_by_person_family: Dict[Tuple[str, str], List[WorklogBlockRecord]] = defaultdict(list)
    wl_all_by_family: Dict[str, List[WorklogBlockRecord]] = defaultdict(list)
    for b in ds.worklog_blocks:
        fam = dist_idx.mode_family(b.task)
        wl_all_by_person_family[(b.annotator_key, fam)].append(b)
        wl_all_by_family[fam].append(b)

    def _check_dist_job_ids(wb: WorklogBlockRecord, matched_rws: List[ReworkRecord]) -> str:
        if not dist_idx.jobs or wb.start_frame is None or wb.end_frame is None:
            return ""
        base_task = strip_rew_suffix(wb.task)
        fam = dist_idx.mode_family(base_task)
        person_blocks = wl_all_by_person_family.get((wb.annotator_key, fam), [])
        all_role_blocks = wl_all_by_family.get(fam, [])
        ann_keys = {wb.annotator_key} if wb.annotator_key else set()

        issues: List[str] = []
        wl_issue = _diagnose_worklog_dist(
            side_label="Work Log",
            wb=wb,
            base_task=base_task,
            is_reviewer=False,
            ann_keys=ann_keys,
            insp_keys=set(),
            matched_rws=matched_rws,
            matched_anns=[],
            person_blocks=person_blocks,
            all_role_blocks=all_role_blocks,
            dist_idx=dist_idx,
        )
        if wl_issue:
            issues.append(wl_issue)

        seen_rw_jids = set()
        for rw in matched_rws:
            if not rw.job_id or rw.job_id in seen_rw_jids:
                continue
            seen_rw_jids.add(rw.job_id)
            rw_issue = _diagnose_review_dist(
                rw=rw,
                base_task=base_task,
                matched_wb=wb,
                worker_blocks=person_blocks,
                all_worker_blocks=all_role_blocks,
                dist_idx=dist_idx,
            )
            if rw_issue:
                issues.append(rw_issue)

        return " | ".join(issues)

    # Index ALL Rework records by (worker_key, task) across ALL dates
    rw_by_wt: Dict[Tuple[str, str], List[ReworkRecord]] = defaultdict(list)
    for r in ds.rework_records:
        if selected_annotators is not None and r.worker_key not in selected_annotators:
            continue
        if r.frames > 0 or r.bbox > 0 or (r.start_frame is not None and r.end_frame is not None):
            rw_by_wt[(r.worker_key, r.task)].append(r)

    # Index ALL Work_log blocks by (annotator_key, task) (for cross-date reservation & N-to-1 merge checks)
    wl_all_by_wt: Dict[Tuple[str, str], List[WorklogBlockRecord]] = defaultdict(list)
    wl_in_range: List[WorklogBlockRecord] = []
    wl_outside: List[WorklogBlockRecord] = []
    for wb in ds.worklog_blocks:
        if selected_annotators is not None and wb.annotator_key not in selected_annotators:
            continue
        wl_all_by_wt[(wb.annotator_key, wb.task)].append(wb)
        if start_date <= wb.date <= end_date:
            wl_in_range.append(wb)
        else:
            wl_outside.append(wb)

    def _exact_match_score(wb: WorklogBlockRecord, c: ReworkRecord, reserved_ids: set) -> Tuple[int, int, int, int, int]:
        """Rank exact-range Review candidates strictly by content (unused, Job ID, Frames/BBOX from Note); never require matching dates."""
        if id(c) in matched_rw_ids:
            used_pen = 2
        elif id(c) in reserved_ids:
            used_pen = 1
        else:
            used_pen = 0
        job_pen = 0 if (wb.job_id and c.job_id and c.job_id == wb.job_id) else (1 if (not wb.job_id or not c.job_id) else 2)
        same_fr = abs(c.frames - wb.frames) <= 1e-6
        same_bb = (wb.bbox > 0 and c.bbox > 0 and abs(c.bbox - wb.bbox) <= 1e-6)
        if same_fr and (same_bb or wb.bbox == 0 or c.bbox == 0):
            val_pen = 0 if same_bb else 1
        elif same_fr:
            val_pen = 2
        else:
            val_pen = 3
        # Final tie-breaker only for completely identical duplicates: prefer review on/after worklog date
        d_ref = c.date_inspect or c.date_work
        order_pen = 0 if (d_ref is not None and d_ref >= wb.date) else 1
        return (used_pen, job_pen, val_pen, order_pen, c.row_num)

    # Pass 0: Pre-reserve Review records that ALREADY exactly match Work_log blocks OUTSIDE [start_date, end_date].
    # Prevents a block in the current period (e.g. 11/25 184~190) from stealing a Review row written on 11/25
    # that actually reviewed an earlier day's Work_log block (e.g. 11/21 177~183)!
    reserved_rw_ids: set = set()
    for wb_out in wl_outside:
        if wb_out.start_frame is None or wb_out.end_frame is None:
            continue
        wt_key = (wb_out.annotator_key, wb_out.task)
        cands = rw_by_wt.get(wt_key, [])
        exact = [
            c for c in cands
            if id(c) not in reserved_rw_ids
            and c.start_frame == wb_out.start_frame and c.end_frame == wb_out.end_frame
            and (not wb_out.job_id or not c.job_id or c.job_id == wb_out.job_id)
        ]
        if exact:
            best = min(exact, key=lambda c: _exact_match_score(wb_out, c, reserved_rw_ids))
            reserved_rw_ids.add(id(best))
            continue
        # Also reserve exact 1-to-N splits belonging strictly to wb_out
        if wb_out.job_id:
            splits = [
                c for c in cands
                if id(c) not in reserved_rw_ids
                and c.job_id == wb_out.job_id
                and c.start_frame is not None and c.end_frame is not None
                and c.start_frame >= wb_out.start_frame and c.end_frame <= wb_out.end_frame
            ]
            if splits:
                s_min = min(c.start_frame for c in splits)
                s_max = max(c.end_frame for c in splits)
                if s_min == wb_out.start_frame and s_max == wb_out.end_frame:
                    for c in splits:
                        reserved_rw_ids.add(id(c))

    resolved_wb_indices: set = set()

    # Pass 1: Exact Start/End Frame matches across ALL in-range Work_log blocks first
    # (so an unreviewed block earlier in the list can NEVER steal another block's exact match).
    for idx_wb, wb in enumerate(wl_in_range):
        if wb.start_frame is None or wb.end_frame is None:
            continue
        wt_key = (wb.annotator_key, wb.task)
        cands = rw_by_wt.get(wt_key, [])
        exact = [
            c for c in cands
            if c.start_frame == wb.start_frame and c.end_frame == wb.end_frame
            and (not wb.job_id or not c.job_id or c.job_id == wb.job_id)
        ]
        if not exact:
            exact = [c for c in cands if c.start_frame == wb.start_frame and c.end_frame == wb.end_frame]
        if not exact:
            continue

        matched_single = min(exact, key=lambda c: _exact_match_score(wb, c, reserved_rw_ids))
        resolved_wb_indices.add(idx_wb)
        _consume_rw(wt_key, [matched_single])

        wl_rng = _fmt_range(wb.start_frame, wb.end_frame)
        wl_loc = f"{wb.sheet_name}!{wb.cell_ref}"
        job_err = _check_dist_job_ids(wb, [matched_single])
        exact_vals = abs(matched_single.frames - wb.frames) <= 1e-6 and abs(matched_single.bbox - wb.bbox) <= 1e-6
        if exact_vals and not job_err:
            continue  # 100% exact match regardless of review date!
        if exact_vals:
            diff_kind, diff_reason = "mismatch", job_err
        else:
            diff_kind, diff_reason = _classify_daily_diff(wb.frames, matched_single.frames, wb.bbox, matched_single.bbox)
            if job_err:
                diff_kind = "mismatch"
                diff_reason = f"{diff_reason} | {job_err}"
        diffs_by_ann_task[wt_key].append(DailyDiffRecord(
            date=wb.date,
            rw_date=matched_single.date_inspect or matched_single.date_work,
            task=wb.task,
            annotator_key=wb.annotator_key,
            annotator=wb.annotator_display,
            wl_frames=wb.frames,
            rw_frames=matched_single.frames,
            wl_bbox=wb.bbox,
            rw_bbox=matched_single.bbox,
            wl_cells=wl_loc,
            rw_rows=_format_rw_locs([matched_single]),
            inspectors=unique_inspector_names([matched_single.inspector]),
            reason=diff_reason,
            kind=diff_kind,
            job_id=wb.job_id or matched_single.job_id,
            wl_range=wl_rng,
            rw_range=_fmt_range(matched_single.start_frame, matched_single.end_frame),
        ))

    # Pass 2: Overlapping Start/End Frame matches for remaining unresolved Work_log blocks (NO date cutoff)
    for idx_wb, wb in enumerate(wl_in_range):
        if idx_wb in resolved_wb_indices or wb.start_frame is None or wb.end_frame is None:
            continue
        wt_key = (wb.annotator_key, wb.task)
        cands = rw_by_wt.get(wt_key, [])
        overlaps: List[ReworkRecord] = []
        for c in cands:
            if c.start_frame is None or c.end_frame is None:
                continue
            if max(wb.start_frame, c.start_frame) > min(wb.end_frame, c.end_frame):
                continue
            if wb.job_id and c.job_id and wb.job_id != c.job_id:
                continue
            # Skip Review rows already claimed as an exact match by another block,
            # unless this Review row strictly encloses wb (N-to-1 merge across multiple WL blocks).
            is_enclosing_merge = (c.start_frame <= wb.start_frame and c.end_frame >= wb.end_frame and (c.start_frame < wb.start_frame or c.end_frame > wb.end_frame))
            if (id(c) in matched_rw_ids or id(c) in reserved_rw_ids) and not is_enclosing_merge:
                continue
            overlaps.append(c)

        if not overlaps:
            continue

        resolved_wb_indices.add(idx_wb)
        _consume_rw(wt_key, overlaps)
        wl_rng = _fmt_range(wb.start_frame, wb.end_frame)
        wl_loc = f"{wb.sheet_name}!{wb.cell_ref}"
        sum_fr = sum(c.frames for c in overlaps)
        sum_bb = sum(c.bbox for c in overlaps)
        min_sf = min(c.start_frame for c in overlaps if c.start_frame is not None)
        max_ef = max(c.end_frame for c in overlaps if c.end_frame is not None)
        job_err = _check_dist_job_ids(wb, overlaps)

        # Check 1-to-N split exact match (1 WL block split into multiple RW rows)
        is_exact_overlap = (
            min_sf == wb.start_frame and max_ef == wb.end_frame
            and abs(sum_fr - wb.frames) <= 1e-6 and abs(sum_bb - wb.bbox) <= 1e-6
        )
        if is_exact_overlap and not job_err:
            continue

        # Check N-to-1 merge exact match (multiple WL blocks merged into 1 RW row)
        if not is_exact_overlap and len(overlaps) == 1:
            rw_one = overlaps[0]
            if rw_one.start_frame is not None and rw_one.end_frame is not None:
                sibs = [
                    s for s in wl_all_by_wt.get(wt_key, [])
                    if s.start_frame is not None and s.end_frame is not None
                    and (not s.job_id or not rw_one.job_id or s.job_id == rw_one.job_id)
                    and max(s.start_frame, rw_one.start_frame) <= min(s.end_frame, rw_one.end_frame)
                ]
                if len(sibs) > 1:
                    s_min = min(s.start_frame for s in sibs)
                    s_max = max(s.end_frame for s in sibs)
                    s_fr = sum(s.frames for s in sibs)
                    s_bb = sum(s.bbox for s in sibs)
                    if s_min == rw_one.start_frame and s_max == rw_one.end_frame and abs(s_fr - rw_one.frames) <= 1e-6 and abs(s_bb - rw_one.bbox) <= 1e-6:
                        if not job_err:
                            continue
                        is_exact_overlap = True

        rw_rng = _fmt_range(min_sf, max_ef)
        if is_exact_overlap and job_err:
            diff_kind = "mismatch"
            reason = job_err
        elif min_sf != wb.start_frame or max_ef != wb.end_frame:
            diff_kind = "mismatch"
            reason = f"Lệch Frame Start/End (Work Log {wl_rng} ≠ Review {rw_rng})"
            if job_err:
                reason = f"{reason} | {job_err}"
        else:
            diff_kind, reason = _classify_daily_diff(wb.frames, sum_fr, wb.bbox, sum_bb)
            if job_err:
                diff_kind = "mismatch"
                reason = f"{reason} | {job_err}"
        rw_dt = min((c.date_inspect or c.date_work for c in overlaps if (c.date_inspect or c.date_work)), default=None)
        diffs_by_ann_task[wt_key].append(DailyDiffRecord(
            date=wb.date,
            rw_date=rw_dt,
            task=wb.task,
            annotator_key=wb.annotator_key,
            annotator=wb.annotator_display,
            wl_frames=wb.frames,
            rw_frames=sum_fr,
            wl_bbox=wb.bbox,
            rw_bbox=sum_bb,
            wl_cells=wl_loc,
            rw_rows=_format_rw_locs(overlaps),
            inspectors=unique_inspector_names(record.inspector for record in overlaps),
            reason=reason,
            kind=diff_kind,
            job_id=wb.job_id or overlaps[0].job_id,
            wl_range=wl_rng,
            rw_range=rw_rng,
        ))

    # Pass 2.5 & 3 & 4: Remaining unresolved Work_log blocks
    for idx_wb, wb in enumerate(wl_in_range):
        if idx_wb in resolved_wb_indices:
            continue
        wt_key = (wb.annotator_key, wb.task)
        cands = rw_by_wt.get(wt_key, [])
        wl_rng = _fmt_range(wb.start_frame, wb.end_frame)
        wl_loc = f"{wb.sheet_name}!{wb.cell_ref}"

        # 2.5. Strict typo-recovery when Start/End Frame has a typo (e.g. Review typed 23000~23049 instead of 33000~33049):
        # MUST match unused & unreserved Review row on SAME (Annotator, Task, Job ID, Frames) AND exact BBOX from Work Log Note!
        # Never steals a Review row belonging to another day's Work Log block, and never uses date as a match filter.
        if wb.start_frame is not None and wb.end_frame is not None and wb.job_id and wb.frames > 0 and wb.bbox > 0:
            same_job_cands = [
                c for c in cands
                if id(c) not in matched_rw_ids
                and id(c) not in reserved_rw_ids
                and c.job_id == wb.job_id
                and abs(c.frames - wb.frames) <= 1e-6
                and c.bbox > 0 and abs(c.bbox - wb.bbox) <= 1e-6
            ]
            if same_job_cands:
                sj_match = min(
                    same_job_cands,
                    key=lambda c: (
                        0 if ((c.date_inspect or c.date_work) is not None and (c.date_inspect or c.date_work) >= wb.date) else 1,
                        c.row_num,
                    ),
                )
                _consume_rw(wt_key, [sj_match])
                rw_rng = _fmt_range(sj_match.start_frame, sj_match.end_frame)
                job_err = _check_dist_job_ids(wb, [sj_match])
                reason = f"Lệch Frame Start/End (Work Log {wl_rng} ≠ Review {rw_rng})"
                if job_err:
                    reason = f"{reason} | {job_err}"
                diffs_by_ann_task[wt_key].append(DailyDiffRecord(
                    date=wb.date,
                    rw_date=sj_match.date_inspect or sj_match.date_work,
                    task=wb.task,
                    annotator_key=wb.annotator_key,
                    annotator=wb.annotator_display,
                    wl_frames=wb.frames,
                    rw_frames=sj_match.frames,
                    wl_bbox=wb.bbox,
                    rw_bbox=sj_match.bbox,
                    wl_cells=wl_loc,
                    rw_rows=_format_rw_locs([sj_match]),
                    inspectors=unique_inspector_names([sj_match.inspector]),
                    reason=reason,
                    kind="mismatch",
                    job_id=wb.job_id,
                    wl_range=wl_rng,
                    rw_range=rw_rng,
                ))
                continue

        # 3. Fallback when WL block lacks Start/End Frame: match unused & unreserved Review by Job ID + Frames/BBOX
        if wb.start_frame is None or wb.end_frame is None:
            job_matches = [
                c for c in cands
                if id(c) not in matched_rw_ids
                and id(c) not in reserved_rw_ids
                and wb.job_id and c.job_id == wb.job_id
            ]
            if job_matches:
                # Prefer exact (frames, bbox) single match if one exists
                exact_fb = [
                    c for c in job_matches
                    if abs(c.frames - wb.frames) <= 1e-6
                    and (wb.bbox == 0 or c.bbox == 0 or abs(c.bbox - wb.bbox) <= 1e-6)
                ]
                if exact_fb:
                    job_matches = [exact_fb[0]]
                _consume_rw(wt_key, job_matches)
                sum_fr = sum(c.frames for c in job_matches)
                sum_bb = sum(c.bbox for c in job_matches)
                if abs(sum_fr - wb.frames) <= 1e-6 and abs(sum_bb - wb.bbox) <= 1e-6:
                    continue
                diff_kind, diff_reason = _classify_daily_diff(wb.frames, sum_fr, wb.bbox, sum_bb)
                rw_dt = job_matches[0].date_inspect or job_matches[0].date_work
                diffs_by_ann_task[wt_key].append(DailyDiffRecord(
                    date=wb.date,
                    rw_date=rw_dt,
                    task=wb.task,
                    annotator_key=wb.annotator_key,
                    annotator=wb.annotator_display,
                    wl_frames=wb.frames,
                    rw_frames=sum_fr,
                    wl_bbox=wb.bbox,
                    rw_bbox=sum_bb,
                    wl_cells=wl_loc,
                    rw_rows=_format_rw_locs(job_matches),
                    inspectors=unique_inspector_names(record.inspector for record in job_matches),
                    reason=diff_reason,
                    kind=diff_kind,
                    job_id=wb.job_id,
                    wl_range=wl_rng,
                    rw_range="",
                ))
                continue

        # 4. Not found anywhere in Rework -> pending_rework (or mismatch if Work Log Job ID is wrong vs Distribution!)
        job_err = _check_dist_job_ids(wb, [])
        diffs_by_ann_task[wt_key].append(DailyDiffRecord(
            date=wb.date,
            rw_date=None,
            task=wb.task,
            annotator_key=wb.annotator_key,
            annotator=wb.annotator_display,
            wl_frames=wb.frames,
            rw_frames=0.0,
            wl_bbox=wb.bbox,
            rw_bbox=0.0,
            wl_cells=wl_loc,
            rw_rows="",
            reason=f"Chưa có data bên Review | {job_err}" if job_err else "Chưa có data bên Review",
            kind="mismatch" if job_err else "pending_rework",
            job_id=wb.job_id,
            wl_range=wl_rng,
            rw_range="",
        ))

    # 5. Audit unmatched Review (Inspection) records in [start_date, end_date] against Distribution Sheet
    if dist_idx.jobs:
        for r in ds.rework_records:
            if id(r) in matched_rw_ids:
                continue
            if selected_annotators is not None and r.worker_key not in selected_annotators:
                continue
            if r.start_frame is None or r.end_frame is None or not r.job_id:
                continue
            r_dt = r.date_work or r.date_inspect
            if r_dt is None or not (start_date <= r_dt <= end_date):
                continue
            base_task = strip_rew_suffix(r.task)
            fam = dist_idx.mode_family(base_task)
            rw_issue = _diagnose_review_dist(
                rw=r,
                base_task=base_task,
                matched_wb=None,
                worker_blocks=wl_all_by_person_family.get((r.worker_key, fam), []),
                all_worker_blocks=wl_all_by_family.get(fam, []),
                dist_idx=dist_idx,
            )
            if rw_issue:
                wt_key = (r.worker_key, r.task)
                diffs_by_ann_task[wt_key].append(DailyDiffRecord(
                    date=r_dt,
                    rw_date=r.date_inspect or r.date_work,
                    task=r.task,
                    annotator_key=r.worker_key,
                    annotator=r.worker_display,
                    wl_frames=0.0,
                    rw_frames=r.frames,
                    wl_bbox=0.0,
                    rw_bbox=r.bbox,
                    wl_cells="",
                    rw_rows=_format_rw_locs([r]),
                    inspectors=unique_inspector_names([r.inspector]),
                    reason=rw_issue,
                    kind="mismatch",
                    job_id=r.job_id,
                    wl_range="",
                    rw_range=_fmt_range(r.start_frame, r.end_frame),
                ))

    return diffs_by_ann_task, rw_agg_all, matched_rw_records


def _build_reviewer_audit(
    ds: LoadedDataset,
    start_date: datetime.date,
    end_date: datetime.date,
    selected_tasks: Optional[set] = None,
) -> Tuple[List[ReviewerAuditSummaryRow], List[ReviewerDiffRecord], List[WorklogNoteRecord]]:
    """Cross-check Reviewer Work Log vs Inspection & Rework, Annotator Work Log, and Distribution Sheet."""
    wl_agg = defaultdict(lambda: [0.0, 0.0, 0.0])  # (insp_key, base_task) -> [frames, bbox, time]
    for r in ds.reviewer_worklog_daily:
        if not (start_date <= r.date <= end_date):
            continue
        base_task = strip_rew_suffix(r.task)
        if selected_tasks is not None and base_task not in selected_tasks and r.task not in selected_tasks:
            continue
        if r.frames == 0 and r.bbox == 0 and r.work_time == 0:
            continue
        k = (r.annotator_key, base_task)
        wl_agg[k][0] += r.frames
        wl_agg[k][1] += r.bbox
        wl_agg[k][2] += r.work_time

    rw_agg = defaultdict(lambda: [0.0, 0.0, 0.0])  # (insp_key, base_task) -> [frames, bbox, time]
    rw_by_it = defaultdict(list)
    for rec in ds.rework_records:
        insp_key = normalize_annotator_key(rec.inspector)
        if insp_key not in FIRST_REVIEWER_KEYS:
            continue
        dt = rec.date_inspect or rec.date_work
        if dt is None or not (start_date <= dt <= end_date):
            continue
        base_task = strip_rew_suffix(rec.task)
        if selected_tasks is not None and base_task not in selected_tasks and rec.task not in selected_tasks:
            continue
        if rec.frames == 0 and rec.bbox == 0 and rec.work_time == 0:
            continue
        rw_by_it[(insp_key, base_task)].append(rec)

    # Index all Rework rows & Reviewer WL blocks (across ALL dates for cross-date matching) & Annotator WL blocks
    rw_all_by_it = defaultdict(list)
    for rec in ds.rework_records:
        insp_key = normalize_annotator_key(rec.inspector)
        if insp_key not in FIRST_REVIEWER_KEYS:
            continue
        rw_all_by_it[(insp_key, strip_rew_suffix(rec.task))].append(rec)

    rev_all_by_it = defaultdict(list)
    for wb in ds.reviewer_worklog_blocks:
        rev_all_by_it[(wb.annotator_key, strip_rew_suffix(wb.task))].append(wb)

    ann_blocks_by_task = defaultdict(list)
    for ab in ds.worklog_blocks:
        ann_blocks_by_task[strip_rew_suffix(ab.task)].append(ab)

    dist_idx = _DistributionIndex(ds.distribution_jobs)
    # Full Reviewer Work_log history (unfiltered by date or selected_tasks) for coverage checks
    rev_all_by_person_family: Dict[Tuple[str, str], List[WorklogBlockRecord]] = defaultdict(list)
    rev_all_by_family: Dict[str, List[WorklogBlockRecord]] = defaultdict(list)
    for wb in ds.reviewer_worklog_blocks:
        fam = dist_idx.mode_family(wb.task)
        rev_all_by_person_family[(wb.annotator_key, fam)].append(wb)
        rev_all_by_family[fam].append(wb)

    def _clean_tn(s: str) -> str:
        return _clean_job_name(s)

    def _tiered_match(
        wb_blk: WorklogBlockRecord,
        cands: list,
        get_tn,
        used_ids: Optional[set] = None,
        reserved_ids: Optional[set] = None,
        single: bool = False,
        max_tier: int = 5,
        alt_job_ids: Optional[set] = None,
    ):
        """
        Match a Reviewer WL block against candidates (Rework rows or Annotator WL blocks) strictly by
        Task, Job ID, Frame Start/End, Frames & BBOX from Note (never using date as a match condition):
          1. Exact Start/End + same Job ID (or confirmed alt Job ID from Review)
          2. Exact Start/End + same task name (no conflicting Job ID), else exact Frames+BBOX (>0),
             else exact Start/End + same task name / unknown ID or task name
          3. Overlapping frames + same Job ID (or alt Job ID) (unclaimed/unreserved)
          4. Strict Start/End typo fallback: same Job ID (or alt Job ID) + exact Frames + exact BBOX (>0)
          5. Overlapping frames + same task name without conflicting Job ID (unclaimed/unreserved)
        Returns (matched_list, tier).
        """
        sf, ef = wb_blk.start_frame, wb_blk.end_frame
        wid = wb_blk.job_id
        alt_ids = alt_job_ids or set()
        wtn = _clean_tn(wb_blk.job_name)
        res_set = reserved_ids or set()
        used_set = used_ids or set()

        def same_id(c) -> bool:
            return bool(wid and c.job_id and c.job_id == wid)

        def same_alt_id(c) -> bool:
            return bool(alt_ids and c.job_id and c.job_id in alt_ids)

        def same_tn(c) -> bool:
            t = get_tn(c)
            return bool(wtn and t and t == wtn)

        def tn_unknown(c) -> bool:
            t = get_tn(c)
            return not wtn or not t or not wid or not c.job_id

        def exact_vals(c) -> bool:
            return (
                wb_blk.frames > 0
                and abs(c.frames - wb_blk.frames) <= 1e-6
                and wb_blk.bbox > 0
                and c.bbox > 0
                and abs(c.bbox - wb_blk.bbox) <= 1e-6
            )

        def no_id_conflict(c) -> bool:
            return (not wid) or (not c.job_id) or (c.job_id == wid) or (c.job_id in alt_ids)

        def has_rng(c) -> bool:
            return c.start_frame is not None and c.end_frame is not None

        def is_free(c) -> bool:
            return id(c) not in used_set and id(c) not in res_set

        def pick(lst):
            if not single or len(lst) <= 1:
                return lst
            def _key(c):
                u_pen = 2 if id(c) in used_set else (1 if id(c) in res_set else 0)
                same_fr = abs(c.frames - wb_blk.frames) <= 1e-6
                same_bb = (wb_blk.bbox > 0 and c.bbox > 0 and abs(c.bbox - wb_blk.bbox) <= 1e-6)
                v_pen = 0 if (same_fr and same_bb) else (1 if same_fr else 2)
                c_dt = getattr(c, "date_inspect", None) or getattr(c, "date_work", None) or getattr(c, "date", None)
                ord_pen = 0 if (c_dt is not None and c_dt >= wb_blk.date) else 1
                return (u_pen, v_pen, ord_pen, getattr(c, "row_num", 0))
            return [min(lst, key=_key)]

        if sf is None or ef is None:
            if (wid or alt_ids) and max_tier >= 4:
                free_id = [c for c in cands if same_id(c) and is_free(c)]
                if free_id:
                    return pick(free_id), 4
                free_alt = [c for c in cands if same_alt_id(c) and is_free(c)]
                if free_alt:
                    return pick(free_alt), 4
            return [], 0
        exact = [c for c in cands if c.start_frame == sf and c.end_frame == ef]
        t1 = [c for c in exact if same_id(c)]
        if t1:
            return pick(t1), 1
        t1b = [c for c in exact if same_alt_id(c)]
        if t1b:
            return pick(t1b), 1
        if max_tier < 2:
            return [], 0
        t2a = [c for c in exact if no_id_conflict(c) and (same_tn(c) or tn_unknown(c))]
        if t2a:
            return pick(t2a), 2
        t2b = [c for c in exact if exact_vals(c)]
        if t2b:
            return pick(t2b), 2
        t2c = [c for c in exact if same_tn(c) or tn_unknown(c)]
        if t2c:
            return pick(t2c), 2
        if max_tier < 3:
            return [], 0
        t3 = [c for c in cands if has_rng(c) and is_free(c) and same_id(c) and max(sf, c.start_frame) <= min(ef, c.end_frame)]
        if t3:
            return t3, 3
        t3b = [c for c in cands if has_rng(c) and is_free(c) and same_alt_id(c) and max(sf, c.start_frame) <= min(ef, c.end_frame)]
        if t3b:
            return t3b, 3
        if max_tier < 4:
            return [], 0
        t4 = [c for c in cands if same_id(c) and is_free(c) and exact_vals(c)]
        if t4:
            return pick(t4), 4
        t4b = [c for c in cands if same_alt_id(c) and is_free(c) and exact_vals(c)]
        if t4b:
            return pick(t4b), 4
        if max_tier < 5:
            return [], 0
        t5 = [
            c for c in cands
            if has_rng(c) and is_free(c) and same_tn(c) and no_id_conflict(c)
            and max(sf, c.start_frame) <= min(ef, c.end_frame)
        ]
        if t5:
            return t5, 5
        return [], 0

    note_counts = defaultdict(int)
    rev_notes: List[WorklogNoteRecord] = []
    for n in ds.reviewer_worklog_notes:
        if not (start_date <= n.date <= end_date):
            continue
        base_task = strip_rew_suffix(n.task)
        if selected_tasks is not None and base_task not in selected_tasks and n.task not in selected_tasks:
            continue
        note_counts[(n.annotator_key, base_task)] += 1
        rev_notes.append(n)
    rev_notes.sort(key=lambda x: (x.annotator_display, x.date, x.task))

    diffs_by_it = defaultdict(list)
    matched_rw_ids = set()

    # Pre-reserve Rework rows that already exactly match outside-period Reviewer Work Log blocks
    reserved_rev_rw_ids: set = set()
    rev_in_range: List[WorklogBlockRecord] = []
    for wb in ds.reviewer_worklog_blocks:
        base_task = strip_rew_suffix(wb.task)
        if start_date <= wb.date <= end_date:
            if selected_tasks is not None and base_task not in selected_tasks and wb.task not in selected_tasks:
                continue
            rev_in_range.append(wb)
        elif wb.start_frame is not None and wb.end_frame is not None:
            it_key = (wb.annotator_key, base_task)
            m_out, _ = _tiered_match(
                wb, rw_all_by_it.get(it_key, []), lambda c: "",
                used_ids=reserved_rev_rw_ids, single=True, max_tier=2,
            )
            for m in m_out:
                reserved_rev_rw_ids.add(id(m))

    # Multi-pass matching for in-range Reviewer WL blocks (Exact first -> Overlaps & Strict Typo fallback)
    rev_rw_matches: Dict[int, Tuple[List[ReworkRecord], int]] = {}
    for idx_wb, wb in enumerate(rev_in_range):
        it_key = (wb.annotator_key, strip_rew_suffix(wb.task))
        m_rws, m_tier = _tiered_match(
            wb, rw_all_by_it.get(it_key, []), lambda c: "",
            used_ids=matched_rw_ids, reserved_ids=reserved_rev_rw_ids, single=True, max_tier=2,
        )
        if m_rws:
            rev_rw_matches[idx_wb] = (m_rws, m_tier)
            for m in m_rws:
                if id(m) not in matched_rw_ids:
                    matched_rw_ids.add(id(m))
                    rw_agg[it_key][0] += m.frames
                    rw_agg[it_key][1] += m.bbox
                    rw_agg[it_key][2] += m.work_time

    for idx_wb, wb in enumerate(rev_in_range):
        if idx_wb in rev_rw_matches:
            continue
        it_key = (wb.annotator_key, strip_rew_suffix(wb.task))
        m_rws, m_tier = _tiered_match(
            wb, rw_all_by_it.get(it_key, []), lambda c: "",
            used_ids=matched_rw_ids, reserved_ids=reserved_rev_rw_ids, single=True, max_tier=5,
        )
        rev_rw_matches[idx_wb] = (m_rws, m_tier)
        for m in m_rws:
            if id(m) not in matched_rw_ids:
                matched_rw_ids.add(id(m))
                rw_agg[it_key][0] += m.frames
                rw_agg[it_key][1] += m.bbox
                rw_agg[it_key][2] += m.work_time

    for idx_wb, wb in enumerate(rev_in_range):
        base_task = strip_rew_suffix(wb.task)
        it_key = (wb.annotator_key, base_task)
        insp_disp = wb.annotator_display
        wl_rng = _fmt_range(wb.start_frame, wb.end_frame)
        wl_loc = f"{wb.sheet_name}!{wb.cell_ref}"

        matched_rws, rw_tier = rev_rw_matches.get(idx_wb, ([], 0))

        # Match against Annotator Work Log (same mode, across ALL dates; scoped by Review worker & Job ID first)
        ann_cands = ann_blocks_by_task.get(base_task, [])
        rw_workers = {c.worker_key for c in matched_rws if c.worker_key}
        rw_jids = {c.job_id for c in matched_rws if c.job_id}
        matched_anns, ann_tier = [], 0
        if rw_workers:
            worker_cands = [a for a in ann_cands if a.annotator_key in rw_workers]
            matched_anns, ann_tier = _tiered_match(
                wb, worker_cands, lambda a: _clean_tn(a.job_name), alt_job_ids=rw_jids
            )
        if not matched_anns:
            matched_anns, ann_tier = _tiered_match(
                wb, ann_cands, lambda a: _clean_tn(a.job_name), alt_job_ids=rw_jids
            )

        rw_fr = sum(c.frames for c in matched_rws)
        rw_bb = sum(c.bbox for c in matched_rws)
        rw_dt = min((c.date_inspect or c.date_work for c in matched_rws if (c.date_inspect or c.date_work)), default=None)
        rw_rng = _fmt_range(
            min((c.start_frame for c in matched_rws if c.start_frame is not None), default=None),
            max((c.end_frame for c in matched_rws if c.end_frame is not None), default=None),
        ) if matched_rws else ""
        ann_fr = sum(a.frames for a in matched_anns)
        ann_bb = sum(a.bbox for a in matched_anns)
        ann_rng = _fmt_range(
            min((a.start_frame for a in matched_anns if a.start_frame is not None), default=None),
            max((a.end_frame for a in matched_anns if a.end_frame is not None), default=None),
        ) if matched_anns else ""
        ann_name = ", ".join(sorted({a.annotator_display for a in matched_anns})) if matched_anns else (
            ", ".join(sorted({c.worker_display for c in matched_rws})) if matched_rws else "—"
        )

        reasons: List[str] = []
        kind = "ok"
        if not matched_rws:
            kind = "pending_rework"
            reasons.append("Chưa có data bên Review")
        else:
            if wl_rng and rw_rng and wl_rng != rw_rng:
                kind = "mismatch"
                reasons.append(f"Lệch Start/End vs Review ({wl_rng} ≠ {rw_rng})")
            if abs(wb.frames - rw_fr) > 1e-6:
                kind = "mismatch"
                reasons.append(f"Lệch Frame vs Review ({int(wb.frames)} ≠ {int(rw_fr)})")
            if wb.bbox > 0 and rw_bb > 0 and abs(wb.bbox - rw_bb) > 1e-6:
                kind = "mismatch"
                reasons.append(f"Lệch BBOX vs Review ({int(wb.bbox)} ≠ {int(rw_bb)})")

        if matched_anns:
            if wl_rng and ann_rng and wl_rng != ann_rng and ann_tier == 4:
                kind = "mismatch"
                reasons.append(f"Lệch Start/End vs WL Annotator ({wl_rng} ≠ {ann_rng})")
            if abs(wb.frames - ann_fr) > 1e-6:
                kind = "mismatch"
                reasons.append(f"Lệch Frame vs WL Annotator ({int(wb.frames)} ≠ {int(ann_fr)})")
            if wb.bbox > 0 and ann_bb > 0 and abs(wb.bbox - ann_bb) > 1e-6:
                kind = "mismatch"
                reasons.append(f"Lệch BBOX vs WL Annotator ({int(wb.bbox)} ≠ {int(ann_bb)})")
        elif wb.start_frame is not None and wb.end_frame is not None:
            if kind == "ok":
                kind = "mismatch"
            reasons.append("Không tìm thấy block tương ứng ở WL Annotator")

        ann_keys = {a.annotator_key for a in matched_anns} | {c.worker_key for c in matched_rws}
        fam = dist_idx.mode_family(base_task)
        dist_issue = _diagnose_worklog_dist(
            side_label="WL Inspector",
            wb=wb,
            base_task=base_task,
            is_reviewer=True,
            ann_keys=ann_keys,
            insp_keys={wb.annotator_key},
            matched_rws=matched_rws,
            matched_anns=matched_anns,
            person_blocks=rev_all_by_person_family.get((wb.annotator_key, fam), []),
            all_role_blocks=rev_all_by_family.get(fam, []),
            dist_idx=dist_idx,
        )
        if dist_issue:
            kind = "mismatch"
            reasons.append(dist_issue)

        if kind != "ok":
            diffs_by_it[it_key].append(ReviewerDiffRecord(
                date=wb.date,
                rw_date=rw_dt,
                inspector_key=wb.annotator_key,
                inspector=insp_disp,
                annotator=ann_name,
                task=base_task,
                job_id=wb.job_id or (matched_rws[0].job_id if matched_rws else ""),
                wl_range=wl_rng,
                rw_range=rw_rng,
                ann_range=ann_rng,
                wl_frames=wb.frames,
                rw_frames=rw_fr,
                ann_frames=ann_fr,
                wl_bbox=wb.bbox,
                rw_bbox=rw_bb,
                ann_bbox=ann_bb,
                wl_cells=wl_loc,
                rw_rows=_format_rw_locs(matched_rws),
                ann_cells=", ".join(f"{a.sheet_name}!{a.cell_ref}" for a in matched_anns),
                reason=" | ".join(reasons),
                kind=kind,
            ))

    # Rework rows in period NOT matched by any Reviewer Work Log block (check across ALL dates before flagging!)
    for it_key, rlist in rw_by_it.items():
        insp_key, base_task = it_key
        rev_cands = rev_all_by_it.get(it_key, [])
        for rec in rlist:
            if id(rec) in matched_rw_ids:
                continue
            dt = rec.date_inspect or rec.date_work
            if dt is None:
                continue
            # Check if a matching Reviewer Work Log block exists on ANY date (handles date lag)
            has_any_wl_match = False
            if rec.start_frame is not None and rec.end_frame is not None:
                for wb_any in rev_cands:
                    if wb_any.start_frame is not None and wb_any.end_frame is not None:
                        if max(rec.start_frame, wb_any.start_frame) <= min(rec.end_frame, wb_any.end_frame):
                            if not rec.job_id or not wb_any.job_id or rec.job_id == wb_any.job_id:
                                has_any_wl_match = True
                                break
            elif rec.job_id:
                has_any_wl_match = any(wb_any.job_id == rec.job_id for wb_any in rev_cands)

            if has_any_wl_match:
                continue

            diffs_by_it[it_key].append(ReviewerDiffRecord(
                date=dt,
                rw_date=dt,
                inspector_key=insp_key,
                inspector=display_annotator_name(insp_key),
                annotator=rec.worker_display,
                task=base_task,
                job_id=rec.job_id,
                wl_range="",
                rw_range=_fmt_range(rec.start_frame, rec.end_frame),
                ann_range="",
                wl_frames=0.0,
                rw_frames=rec.frames,
                ann_frames=0.0,
                wl_bbox=0.0,
                rw_bbox=rec.bbox,
                ann_bbox=0.0,
                wl_cells="",
                rw_rows=_format_rw_locs([rec]),
                ann_cells="",
                reason="Có bên Review nhưng chưa ghi Work Log Inspector",
                kind="pending_rework",
            ))

    summary_rows: List[ReviewerAuditSummaryRow] = []
    all_keys = set(wl_agg.keys()) | set(rw_agg.keys())
    for insp_key, base_task in sorted(all_keys, key=lambda kv: (kv[1], display_annotator_name(kv[0]))):
        wl_fr, wl_bb, wl_tm = wl_agg.get((insp_key, base_task), (0.0, 0.0, 0.0))
        rw_fr, rw_bb, rw_tm = rw_agg.get((insp_key, base_task), (0.0, 0.0, 0.0))
        if wl_fr == 0 and wl_bb == 0 and wl_tm == 0 and rw_fr == 0 and rw_bb == 0 and rw_tm == 0:
            continue
        it_diffs = sorted(diffs_by_it.get((insp_key, base_task), []), key=lambda d: d.date)
        summary_rows.append(ReviewerAuditSummaryRow(
            task=base_task,
            inspector_key=insp_key,
            inspector=display_annotator_name(insp_key),
            wl_frames=wl_fr,
            rw_frames=rw_fr,
            wl_bbox=wl_bb,
            rw_bbox=rw_bb,
            wl_time=wl_tm,
            rw_time=rw_tm,
            note_count=note_counts.get((insp_key, base_task), 0),
            daily_diffs=it_diffs,
        ))

    all_rev_diffs: List[ReviewerDiffRecord] = []
    for r in summary_rows:
        all_rev_diffs.extend(r.daily_diffs)
    all_rev_diffs.sort(key=lambda d: (0 if d.kind == "mismatch" else 1, d.inspector.upper(), d.date, d.task))

    return summary_rows, all_rev_diffs, rev_notes


def build_report(
    ds: LoadedDataset,
    start_date: datetime.date,
    end_date: datetime.date,
    selected_annotators: Optional[set] = None,  # set of annotator_keys, None = all
    selected_tasks: Optional[set] = None,       # set of task strings for all report views (Task/Annotator/Reviewer/Xep_Hang/Audit), None = all
    source_mode: str = "rework",                # "rework" or "worklog"
    rework_date_mode: str = "col_v",            # legacy parameter (ignored; matched by Job ID + Frame Start/End)
) -> ReportResult:
    # Aggregate Work_log by (annotator_key, task)
    wl_agg_all = defaultdict(lambda: [0.0, 0.0, 0.0])  # [frames, bbox, work_time]
    for r in ds.worklog_daily:
        if not (start_date <= r.date <= end_date):
            continue
        if selected_annotators is not None and r.annotator_key not in selected_annotators:
            continue
        if r.frames == 0 and r.bbox == 0 and r.work_time == 0:
            continue
        k = (r.annotator_key, r.task)
        wl_agg_all[k][0] += r.frames
        wl_agg_all[k][1] += r.bbox
        wl_agg_all[k][2] += r.work_time

    # Count notes in range
    note_counts_all = defaultdict(int)
    filtered_notes: List[WorklogNoteRecord] = []
    for n in ds.worklog_notes:
        if not (start_date <= n.date <= end_date):
            continue
        if selected_annotators is not None and n.annotator_key not in selected_annotators:
            continue
        note_counts_all[(n.annotator_key, n.task)] += 1
        if selected_tasks is None or n.task in selected_tasks:
            filtered_notes.append(n)
    filtered_notes.sort(key=lambda x: (x.annotator_display, x.date, x.task))

    # Match Review rows directly to Work_log blocks in [start_date, end_date] by Job ID & Start/End Frame
    diffs_by_ann_task, rw_agg_all, matched_rw_records = _match_blocks_with_frame_ranges(ds, start_date, end_date, selected_annotators)

    # Combine ALL (annotator, task) rows
    all_keys = set(wl_agg_all.keys()) | set(rw_agg_all.keys())
    unfiltered_task_rows: List[AggregatedRow] = []
    for ann_key, task in all_keys:
        wl_fr, wl_bb, wl_tm = wl_agg_all.get((ann_key, task), (0.0, 0.0, 0.0))
        rw_fr, rw_bb, err1, err2, err1_bb, err2_bb = rw_agg_all.get((ann_key, task), (0.0, 0.0, 0.0, 0.0, 0.0, 0.0))

        if source_mode == "worklog":
            wl_load, wl_box = wl_fr, wl_bb
        else:
            wl_load, wl_box = rw_fr, rw_bb

        if wl_load == 0 and wl_box == 0 and wl_tm == 0 and err1 == 0 and err2 == 0 and wl_fr == 0 and rw_fr == 0:
            continue

        disp = ds.annotators.get(ann_key, display_annotator_name(ann_key))
        unfiltered_task_rows.append(AggregatedRow(
            task=task,
            annotator_key=ann_key,
            annotator=disp,
            work_load=wl_load,
            work_bbox=wl_box,
            work_time=wl_tm,
            err_first=err1,
            err_second=err2,
            err_first_bbox=err1_bb,
            err_second_bbox=err2_bb,
            wl_frames=wl_fr,
            wl_bbox=wl_bb,
            rw_frames=rw_fr,
            rw_bbox=rw_bb,
            note_count=note_counts_all.get((ann_key, task), 0),
            daily_diffs=sorted(diffs_by_ann_task.get((ann_key, task), []), key=lambda d: d.date),
        ))

    # Filter rows by selected_tasks for Template 1 (By TASK) and Audit tab
    all_rows: List[AggregatedRow] = [
        r for r in unfiltered_task_rows
        if selected_tasks is None or r.task in selected_tasks
    ]

    # Collect filtered daily diffs for Audit tab (real mismatches first, then pending rework)
    filtered_daily_diffs: List[DailyDiffRecord] = []
    for r in all_rows:
        filtered_daily_diffs.extend(r.daily_diffs)
    filtered_daily_diffs.sort(key=lambda d: (0 if d.kind == "mismatch" else 1, d.annotator.upper(), d.date, d.task))

    # Build Template 1: Group by TASK (Workers first: OD, SSEG, PFE, ANPR; then 1st Reviewers: OD_REW, SSEG_REW, PFE_REW, ANPR_REW)
    task_priority = {
        "OD": 0, "SSEG": 1, "PFE": 2, "ANPR": 3,
        "OD_REW": 10, "SSEG_REW": 11, "PFE_REW": 12, "ANPR_REW": 13,
    }
    grouped = defaultdict(list)
    for row in all_rows:
        grouped[row.task].append(row)

    task_groups: List[TaskSummary] = []
    for task in sorted(grouped.keys(), key=lambda t: (1 if t.endswith("_REW") else 0, task_priority.get(t, 99), t)):
        t_rows = sorted(grouped[task], key=lambda r: r.annotator.upper())
        task_groups.append(TaskSummary(
            task=task,
            rows=t_rows,
            total_work_load=sum(r.work_load for r in t_rows),
            total_work_bbox=sum(r.work_bbox for r in t_rows),
            total_work_time=sum(r.work_time for r in t_rows),
            total_err_first=sum(r.err_first for r in t_rows),
            total_err_second=sum(r.err_second for r in t_rows),
            total_err_first_bbox=sum(r.err_first_bbox for r in t_rows),
            total_err_second_bbox=sum(r.err_second_bbox for r in t_rows),
        ))

    # Build Template 2: Grand total across selected tasks per Annotator/Reviewer (Workers A-Z, then 1st Reviewers A-Z)
    by_ann = defaultdict(list)
    for row in all_rows:
        by_ann[row.annotator_key].append(row)

    annotator_rows: List[AggregatedRow] = []
    for ann_key, rlist in by_ann.items():
        tasks_joined = ", ".join(sorted(set(r.task for r in rlist)))
        combined_diffs: List[DailyDiffRecord] = []
        for r in rlist:
            combined_diffs.extend(r.daily_diffs)
        combined_diffs.sort(key=lambda d: (d.date, d.task))
        annotator_rows.append(AggregatedRow(
            task=tasks_joined,
            annotator_key=ann_key,
            annotator=rlist[0].annotator,
            work_load=sum(r.work_load for r in rlist),
            work_bbox=sum(r.work_bbox for r in rlist),
            work_time=sum(r.work_time for r in rlist),
            err_first=sum(r.err_first for r in rlist),
            err_second=sum(r.err_second for r in rlist),
            err_first_bbox=sum(r.err_first_bbox for r in rlist),
            err_second_bbox=sum(r.err_second_bbox for r in rlist),
            wl_frames=sum(r.wl_frames for r in rlist),
            wl_bbox=sum(r.wl_bbox for r in rlist),
            rw_frames=sum(r.rw_frames for r in rlist),
            rw_bbox=sum(r.rw_bbox for r in rlist),
            note_count=sum(r.note_count for r in rlist),
            daily_diffs=combined_diffs,
        ))
    annotator_rows.sort(key=lambda r: (1 if r.is_reviewer else 0, r.annotator.upper()))

    all_rows.sort(key=lambda r: (1 if r.task.endswith("_REW") else 0, task_priority.get(r.task, 99), r.task, r.annotator.upper()))

    # Build Inspector Groups (1st Reviewers: HIEN_03, KNGAN, MLINH, NGAN, NGUYEN, THUY, XUAN)
    # Grouped by INSPECTOR -> Annotator (exact match to sample template)
    insp_worker_agg = defaultdict(lambda: [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0])  # [fr, bb, time, e1, e2, e1_bb, e2_bb]
    for rec in matched_rw_records:
        if selected_tasks is not None and rec.task not in selected_tasks:
            continue
        insp_key = normalize_annotator_key(rec.inspector)
        if insp_key not in FIRST_REVIEWER_KEYS:
            continue
        k = (insp_key, rec.worker_key)
        insp_worker_agg[k][0] += rec.frames
        insp_worker_agg[k][1] += rec.bbox
        insp_worker_agg[k][2] += rec.work_time
        insp_worker_agg[k][3] += rec.err_first
        insp_worker_agg[k][4] += rec.err_second
        insp_worker_agg[k][5] += rec.err_first_bbox
        insp_worker_agg[k][6] += rec.err_second_bbox

    by_insp: Dict[str, List[InspectorWorkerRow]] = defaultdict(list)
    for (insp_key, w_key), vals in insp_worker_agg.items():
        if vals[0] == 0 and vals[1] == 0 and vals[2] == 0:
            continue
        by_insp[insp_key].append(InspectorWorkerRow(
            inspector_key=insp_key,
            inspector=display_annotator_name(insp_key),
            annotator_key=w_key,
            annotator=ds.annotators.get(w_key, display_annotator_name(w_key)),
            work_load=vals[0],
            work_bbox=vals[1],
            work_time=vals[2],
            err_first=vals[3],
            err_second=vals[4],
            err_first_bbox=vals[5],
            err_second_bbox=vals[6],
        ))

    inspector_groups: List[InspectorSummary] = []
    for insp_key in sorted(by_insp.keys(), key=lambda k: display_annotator_name(k)):
        i_rows = sorted(by_insp[insp_key], key=lambda r: r.annotator.upper())
        inspector_groups.append(InspectorSummary(
            inspector_key=insp_key,
            inspector=display_annotator_name(insp_key),
            rows=i_rows,
            total_work_load=sum(r.work_load for r in i_rows),
            total_work_bbox=sum(r.work_bbox for r in i_rows),
            total_work_time=sum(r.work_time for r in i_rows),
            total_err_first=sum(r.err_first for r in i_rows),
            total_err_second=sum(r.err_second for r in i_rows),
            total_err_first_bbox=sum(r.err_first_bbox for r in i_rows),
            total_err_second_bbox=sum(r.err_second_bbox for r in i_rows),
        ))

    rev_audit_rows, rev_daily_diffs, rev_notes = _build_reviewer_audit(
        ds, start_date, end_date, selected_tasks=selected_tasks
    )

    return ReportResult(
        start_date=start_date,
        end_date=end_date,
        source_mode=source_mode,
        rework_date_mode=rework_date_mode,
        task_groups=task_groups,
        annotator_rows=annotator_rows,
        all_rows=all_rows,
        filtered_notes=filtered_notes,
        daily_diffs=filtered_daily_diffs,
        inspector_groups=inspector_groups,
        reviewer_audit_rows=rev_audit_rows,
        reviewer_daily_diffs=rev_daily_diffs,
        reviewer_notes=rev_notes,
    )
