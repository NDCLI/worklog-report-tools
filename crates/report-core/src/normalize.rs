use regex::Regex;
use std::sync::LazyLock;

pub const FIRST_REVIEWER_KEYS: &[&str] =
    &["MLINH", "THUY", "NGAN", "XUAN", "HIEN03", "KNGAN", "NGUYEN"];
pub const SKIP_NON_DATA_WORKLOG_SHEETS: &[&str] = &["SAMPLE", "HIEN", "CUC"];
pub const SKIP_REWORK_SHEETS: &[&str] = &[
    "EXAMPLE(ANPR_ENG_230704)",
    "THUY(",
    "PANKYO (HIEN)",
    "HIEN(HOA,XAY,CLINH,CUC)",
    "CUC (HUE,TAM,HIEN)",
];
pub const INACTIVE_ANNOTATOR_KEYS: &[&str] =
    &["CUC", "HIEN", "HUE", "XAY", "PANKYO", "MJ", "SJ", "HJ"];
pub const SUBROW_KEYWORDS: &[&str] = &[
    "_PASS",
    "_START",
    "_END",
    "START_FRAME",
    "END_FRAME",
    "_SKIP",
];
pub const PREFERRED_DISPLAY_NAMES: &[&str] = &[
    "CLINH", "DHIEN", "DUNG", "HOA", "HOA.ht", "HUONG", "HUYEN", "LANH", "MAI", "NMAI", "OANH",
    "TIEN", "TOAN", "TONG", "TU", "TUYET", "CHINH", "TAM", "MLINH", "THUY", "NGAN", "XUAN",
    "HIEN_03", "KNGAN", "NGUYEN",
];
pub const PREFIXES: &[&str] = &["OD_", "PFE_", "SSEG_", "ANPR_", "PPE_", "DPM_"];
pub fn normalize_annotator_key(name: &str) -> String {
    let s: String = name
        .to_uppercase()
        .chars()
        .filter(char::is_ascii_alphanumeric)
        .collect();
    if s == "MYLINH" {
        "MLINH".into()
    } else {
        s
    }
}
pub fn display_annotator_name(name: &str) -> String {
    static NAMES: LazyLock<std::collections::HashMap<String, &str>> = LazyLock::new(|| {
        PREFERRED_DISPLAY_NAMES
            .iter()
            .map(|&n| (normalize_annotator_key(n), n))
            .collect()
    });
    NAMES
        .get(&normalize_annotator_key(name))
        .map_or_else(|| name.trim().to_uppercase(), |s| s.to_string())
}
pub fn normalize_task(task: &str) -> String {
    task.trim().to_uppercase()
}
pub fn strip_rew_suffix(task: &str) -> String {
    let t = normalize_task(task);
    t.strip_suffix("_REW").unwrap_or(&t).to_string()
}
pub fn normalize_job_name(s: &str) -> String {
    s.split_whitespace().collect::<String>().to_uppercase()
}
pub static HINT: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\(([^)]*)\)").unwrap());
pub fn clean_job_name(s: &str) -> String {
    normalize_job_name(&HINT.replace_all(s, ""))
}
pub fn display_job_name(s: &str) -> String {
    let t = HINT
        .replace_all(s, "")
        .lines()
        .map(str::trim)
        .filter(|x| !x.is_empty())
        .collect::<Vec<_>>()
        .join(" ");
    if t.is_empty() {
        s.trim().lines().next().unwrap_or_default().trim().into()
    } else {
        t
    }
}
pub fn task_names_match(a: &str, b: &str) -> bool {
    let (a, b) = (clean_job_name(a), clean_job_name(b));
    a.is_empty()
        || b.is_empty()
        || a == b
        || PREFIXES
            .iter()
            .any(|p| a.strip_prefix(p) == Some(b.as_str()))
}
pub fn parse_box_from_note(note: &str) -> (Option<i64>, Vec<i64>) {
    static RE: LazyLock<Regex> =
        LazyLock::new(|| Regex::new(r"(?i)(?:b?box|lbox)\s*[:;=\-\s]\s*(\d+)").unwrap());
    let nums: Vec<i64> = RE
        .captures_iter(note)
        .filter_map(|m| m[1].parse().ok())
        .collect();
    (
        (!nums.is_empty()).then(|| nums.iter().copied().fold(0i64, i64::saturating_add)),
        nums,
    )
}
pub fn extract_id(s: &str, kind: &str) -> String {
    s.split(kind)
        .skip(1)
        .map(|x| {
            x.chars()
                .take_while(char::is_ascii_digit)
                .collect::<String>()
        })
        .find(|x| !x.is_empty())
        .unwrap_or_default()
}
pub fn person_key(raw: &str) -> String {
    static NUM: LazyLock<Regex> =
        LazyLock::new(|| Regex::new(r"(^|[^A-Za-z0-9._])\d+\s*[-~–—]?\s*\d*\b").unwrap());
    normalize_annotator_key(&NUM.replace_all(&HINT.replace_all(raw, " "), " "))
}
