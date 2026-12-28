use super::*;
use regex::Regex;
use std::sync::LazyLock;
type Job = DistributionJobRecord;
type Group<'a> = Vec<&'a Job>;
fn merge(mut spans: Vec<Span>) -> Vec<Span> {
    spans.sort_unstable();
    let mut out: Vec<Span> = vec![];
    for (a, b) in spans {
        if let Some(last) = out.last_mut().filter(|v| a <= v.1.saturating_add(1)) {
            last.1 = last.1.max(b)
        } else {
            out.push((a, b))
        }
    }
    out
}
fn count(spans: &[Span]) -> i64 {
    spans.iter().map(|&(a, b)| b - a + 1).sum()
}
pub fn parse_person_frame_subranges(raw: &str, person: &str, job: Span) -> Vec<Span> {
    static RANGE: LazyLock<Regex> =
        LazyLock::new(|| Regex::new(r"^(\d*)\s*[-~–—]+\s*(\d*)$").unwrap());
    let mut found = vec![];
    if person.is_empty() {
        return vec![job];
    }
    for t in raw
        .split([';', ',', '\n', '/'])
        .filter(|t| person_key(t) == person)
    {
        if !HINT.is_match(t) {
            return vec![job];
        }
        for m in HINT.captures_iter(t) {
            let s = m[1].trim();
            let p = if let Ok(n) = s.parse::<u32>() {
                (n as i64, n as i64)
            } else if let Some(c) = RANGE.captures(s) {
                let bound = |s: &str, d| {
                    if s.is_empty() {
                        Some(d)
                    } else {
                        s.parse::<i64>().ok()
                    }
                };
                let (Some(a), Some(b)) = (bound(&c[1], job.0), bound(&c[2], job.1)) else {
                    return vec![job];
                };
                (a, b)
            } else {
                return vec![job];
            };
            if p.0 > p.1 || !contains(job, p) {
                return vec![job];
            }
            found.push(p);
        }
    }
    if found.is_empty() {
        vec![job]
    } else {
        merge(found)
    }
}
fn bounds(g: &[&Job]) -> Span {
    (
        g.iter().map(|s| s.start_frame).min().unwrap_or(0),
        g.iter().map(|s| s.end_frame).max().unwrap_or(0),
    )
}
fn covers(g: &[&Job], span: Span) -> bool {
    !g.is_empty() && contains(bounds(g), span)
}
fn label(g: &[&Job]) -> String {
    let (a, b) = bounds(g);
    format!("{a}~{b}")
}
fn title(j: &Job) -> &str {
    or(&j.task_name, &j.task_name_key)
}
fn group<'a>(jobs: impl IntoIterator<Item = &'a Job>) -> Vec<Group<'a>> {
    let mut index = IndexMap::new();
    for j in jobs {
        index
            .entry((
                &j.sheet_name,
                or(&j.cvat_task_id, &j.task_name_key),
                &j.job_id,
            ))
            .or_insert_with(Vec::new)
            .push(j)
    }
    index.into_values().collect()
}
fn same(b: &Block, exclude: Option<&Block>) -> bool {
    exclude.is_some_and(|e| {
        b.sheet_name == e.sheet_name && b.cell_ref == e.cell_ref && b.date == e.date
    })
}
struct Evidence<'a> {
    span: Span,
    workers: HashSet<&'a str>,
    inspector: Option<&'a str>,
    person: &'a str,
    history: &'a [&'a Block],
    exclude: Option<&'a Block>,
}
impl Evidence<'_> {
    fn owner(&self, g: &[&Job]) -> bool {
        g.iter().any(|j| {
            j.assignee_keys
                .iter()
                .any(|k| self.workers.contains(k.as_str()))
        })
    }
    fn inspects(&self, g: &[&Job]) -> bool {
        self.inspector
            .is_some_and(|k| g.iter().any(|j| j.reviewer_keys.iter().any(|x| x == k)))
    }
    fn rank(&self, g: &[&Job]) -> (bool, bool, usize) {
        (!self.owner(g), !self.inspects(g), g[0].row_num)
    }
    fn prior<'b>(&'b self, jid: &'b str) -> impl Iterator<Item = &'b &'b Block> + 'b {
        self.history.iter().filter(move |b| {
            b.annotator_key == self.person && !same(b, self.exclude) && b.job_id == jid
        })
    }
    fn range_already_logged_on_job(&self, jid: &str) -> bool {
        self.prior(jid).any(|b| {
            b.range()
                .is_some_and(|(a, z)| overlap(self.span, ordered(a, z)))
        })
    }
    // Use the complete role history, including work before and after the selected period.
    fn job_worklog_coverage(&self, g: &[&Job]) -> (i64, i64, i64) {
        let job = bounds(g);
        let mut target = vec![];
        for j in g {
            let (keys, raw) = if self.inspector.is_some() {
                (&j.reviewer_keys, &j.reviewer_raw)
            } else {
                (&j.assignee_keys, &j.assignee_raw)
            };
            if keys.iter().any(|k| k == self.person) {
                target.extend(parse_person_frame_subranges(
                    raw,
                    self.person,
                    (j.start_frame, j.end_frame),
                ));
            }
        }
        if target.is_empty() {
            target.push(job)
        }
        let target = merge(target);
        let mut all = vec![];
        let mut own = vec![];
        for b in self
            .history
            .iter()
            .filter(|b| b.job_id == g[0].job_id && !same(b, self.exclude))
        {
            if let Some((a, z)) = b.range() {
                let (a, z) = ordered(a, z);
                let x = (job.0.max(a), job.1.min(z));
                if x.0 > x.1 {
                    continue;
                }
                all.push(x);
                if b.annotator_key == self.person {
                    for &(lo, hi) in &target {
                        if overlap(x, (lo, hi)) {
                            own.push((lo.max(x.0), hi.min(x.1)))
                        }
                    }
                }
            }
        }
        let total = count(&target);
        let logged = count(&merge(own));
        let left = job.1 - job.0 + 1 - count(&merge(all));
        (logged, (total - logged).min(left), total)
    }
    fn exhausted(&self, rec: &[&Job], frames: f64) -> Option<i64> {
        if rec.is_empty() {
            return None;
        }
        let (logged, left, _) = self.job_worklog_coverage(rec);
        (left == 0 || (logged > 0 && frames > left as f64)).then_some(left)
    }
    fn fallback(&self, side: &str, jid: &str, task: &str, rec: &[&Job], jobs: &[&Job]) -> String {
        let (sf, ef) = self.span;
        let candidates = group(jobs.iter().copied());
        let best = candidates
            .iter()
            .filter(|g| covers(g, (sf, sf)))
            .min_by_key(|g| (!covers(g, self.span), g[0].job_id != jid, self.rank(g)));
        let wrong_frame = || {
            format!(
                "{side} · Sai Frame: {sf}~{ef} → Job {jid} ({}) [{task}]",
                label(rec)
            )
        };
        if let Some(g) = best {
            if self.owner(rec) {
                if !self.owner(g) {
                    return wrong_frame();
                }
                return format!(
                    "{side} · Lệch ID/Frame: ID {jid} ({}) ≠ Frame {} ({}) [{task}]",
                    label(rec),
                    g[0].job_id,
                    label(g)
                );
            }
            return wrong_id(side, jid, g, task);
        }
        if !rec.is_empty() {
            wrong_frame()
        } else {
            format!("{side} · Frame {sf}~{ef} không thuộc Job nào [{task}]")
        }
    }
}
fn wrong_id(side: &str, jid: &str, g: &[&Job], task: &str) -> String {
    format!(
        "{side} · Sai ID Job: {} → {} ({}) [{task}]",
        or(jid, "(trống)"),
        g[0].job_id,
        label(g)
    )
}
fn exhausted_msg(side: &str, task: &str, g: &[&Job], left: i64) -> String {
    let detail = if left == 0 {
        "đã ghi đủ ở Work Log".into()
    } else {
        format!("chỉ còn {left} frame chưa ghi ở Work Log")
    };
    format!(
        "{side} · Sai Task/ID Job: '{task}' (Job {}, {}) {detail}",
        g[0].job_id,
        label(g)
    )
}
#[derive(Default)]
pub struct DistributionIndex<'a> {
    sheets: HashMap<String, Group<'a>>,
    names: HashMap<&'a str, Group<'a>>,
    ids: HashMap<&'a str, Group<'a>>,
    history: HashMap<String, Vec<&'a Block>>,
}
impl<'a> DistributionIndex<'a> {
    pub fn new(jobs: &'a [Job], history: &'a [Block]) -> Self {
        let mut idx = Self::default();
        for j in jobs {
            idx.sheets
                .entry(normalize_task(&j.sheet_name))
                .or_default()
                .push(j);
            if !j.task_name_key.is_empty() {
                idx.names.entry(&j.task_name_key).or_default().push(j)
            }
            idx.ids.entry(&j.job_id).or_default().push(j);
        }
        for b in history {
            idx.history
                .entry(idx.mode_family(&b.task))
                .or_default()
                .push(b)
        }
        idx
    }
    pub fn mode_sheets(&self, task: &str) -> Vec<String> {
        let base = strip_rew_suffix(task);
        if self.sheets.contains_key(&base) {
            let mut sheets = vec![base.clone()];
            let extra: &[&str] = match base.as_str() {
                "OD" => &["OD_V1.2", "OD_V2.2"],
                "PPE" => &["CPPE"],
                _ => &[],
            };
            for &s in extra {
                if self.sheets.contains_key(s) {
                    sheets.push(s.into())
                }
            }
            return sheets;
        }
        if let Some((prefix, _)) = base.split_once('_') {
            if self.sheets.contains_key(prefix) {
                return vec![prefix.into()];
            }
        }
        vec![]
    }
    pub fn mode_family(&self, task: &str) -> String {
        self.mode_sheets(task)
            .into_iter()
            .next()
            .unwrap_or_else(|| strip_rew_suffix(task))
    }
    fn mode(&self, task: &str) -> Group<'a> {
        self.mode_sheets(task)
            .iter()
            .flat_map(|s| self.sheets[s].iter().copied())
            .collect()
    }
    fn history(&self, task: &str) -> &[&'a Block] {
        self.history
            .get(&self.mode_family(task))
            .map_or(&[], Vec::as_slice)
    }
    fn by_name(&self, name: &str, task: &str) -> Group<'a> {
        let key = clean_job_name(name);
        if key.is_empty() {
            return vec![];
        }
        let mut keys = vec![key.as_str()];
        if let Some(k) = PREFIXES.iter().find_map(|p| key.strip_prefix(p)) {
            keys.push(k)
        }
        for sh in self.mode_sheets(task) {
            for &k in &keys {
                if let Some(v) = self.names.get(k) {
                    let hits: Vec<_> = v
                        .iter()
                        .copied()
                        .filter(|j| normalize_task(&j.sheet_name) == sh)
                        .collect();
                    if !hits.is_empty() {
                        return hits;
                    }
                }
            }
        }
        for k in keys {
            if let Some(v) = self.names.get(k) {
                return v.clone();
            }
        }
        let mut partial = self
            .names
            .iter()
            .filter(|(k, _)| key.contains(**k) || k.contains(&key));
        if let (Some((_, v)), None) = (partial.next(), partial.next()) {
            return v.clone();
        }
        vec![]
    }
    fn same_task(&self, rec: &[&Job]) -> Group<'a> {
        let Some(j) = rec.first() else { return vec![] };
        self.sheets[&normalize_task(&j.sheet_name)]
            .iter()
            .copied()
            .filter(|s| {
                if j.cvat_task_id.is_empty() {
                    s.task_name_key == j.task_name_key
                } else {
                    s.cvat_task_id == j.cvat_task_id
                }
            })
            .collect()
    }
    fn by_id(&self, id: &str, task: &str, pref: &str, e: &Evidence) -> Group<'a> {
        if id.is_empty() {
            return vec![];
        }
        let Some(all) = self.ids.get(id) else {
            return vec![];
        };
        let mut groups = group(self.mode_sheets(task).iter().flat_map(|s| {
            all.iter()
                .copied()
                .filter(move |j| normalize_task(&j.sheet_name) == *s)
        }));
        if groups.is_empty() {
            groups = group(all.iter().copied());
            if groups.len() != 1 {
                return vec![];
            }
        }
        groups
            .into_iter()
            .min_by_key(|g| {
                (
                    !pref.is_empty() && g[0].task_name_key != pref,
                    !covers(g, e.span),
                    e.rank(g),
                )
            })
            .unwrap_or_default()
    }

    pub fn diagnose_worklog_dist(
        &self,
        b: &Block,
        rws: &[&Review],
        anns: &[&Block],
        reviewer: bool,
    ) -> String {
        let Some((a, z)) = b.range() else {
            return String::new();
        };
        if self.sheets.is_empty() {
            return String::new();
        }
        let task = strip_rew_suffix(&b.task);
        let side = if reviewer { "WL Inspector" } else { "Work Log" };
        let span = ordered(a, z);
        let workers = if reviewer {
            anns.iter()
                .map(|w| w.annotator_key.as_str())
                .chain(rws.iter().map(|r| r.worker_key.as_str()))
                .collect()
        } else {
            HashSet::from([b.annotator_key.as_str()])
        };
        let e = Evidence {
            span,
            workers,
            inspector: reviewer.then_some(&b.annotator_key),
            person: &b.annotator_key,
            history: self.history(&task),
            exclude: Some(b),
        };
        let id = b.job_id.as_str();
        let raw = display_job_name(&b.job_name);
        let mut jobs = self.by_name(&b.job_name, &task);
        let rec = if jobs.is_empty() {
            let rec = self.by_id(id, &task, "", &e);
            jobs = self.same_task(&rec);
            rec
        } else {
            group(jobs.iter().copied().filter(|j| j.job_id == id))
                .into_iter()
                .min_by_key(|g| (!covers(g, span), e.rank(g)))
                .unwrap_or_default()
        };
        if covers(&rec, span) {
            if !raw.is_empty() && !task_names_match(&b.job_name, &rec[0].task_name) {
                return format!(
                    "{side} · Sai Task: '{raw}' → '{}' (Job {id})",
                    rec[0].task_name
                );
            }
            return String::new();
        }
        let mode = self.mode(&task);
        if jobs.is_empty() && mode.is_empty() {
            return String::new();
        }
        if !id.is_empty() && rec.is_empty() {
            if let Some(g) = group(mode.iter().copied().filter(|j| j.job_id == id))
                .into_iter()
                .filter(|g| covers(g, span))
                .min_by_key(|g| e.rank(g))
            {
                return format!(
                    "{side} · Sai Task: '{}' → '{}' (Job {id})",
                    or(&raw, "(trống)"),
                    title(g[0])
                );
            }
        }
        let left = e.exhausted(&rec, b.frames);
        // First use a confirmed Review job. Then use the worker's own log.
        let pref = clean_job_name(anns.first().unwrap_or(&b).job_name.as_str());
        let mut actual = rws
            .iter()
            .filter(|r| {
                !r.job_id.is_empty()
                    && r.job_id != id
                    && r.range()
                        .is_some_and(|(a, z)| contains(ordered(a, z), span))
            })
            .map(|r| self.by_id(&r.job_id, &task, &pref, &e))
            .find(|g| {
                covers(g, span)
                    && (e.workers.is_empty()
                        || g.iter().all(|j| j.assignee_keys.is_empty())
                        || e.owner(g))
            });
        let unlogged = |g: &Group| covers(g, span) && !e.range_already_logged_on_job(&g[0].job_id);
        for ann in anns {
            if actual.is_some() {
                break;
            }
            if !ann.job_name.is_empty() && !task_names_match(&b.job_name, &ann.job_name) {
                actual = group(self.by_name(&ann.job_name, &task))
                    .into_iter()
                    .filter(unlogged)
                    .min_by_key(|g| e.rank(g))
            } else if !ann.job_id.is_empty() && ann.job_id != id {
                let g = self.by_id(&ann.job_id, &task, "", &e);
                if covers(&g, span) {
                    actual = Some(g)
                }
            }
        }
        if actual.is_none() && (rec.is_empty() || left.is_some() || !e.owner(&rec)) {
            actual = group(jobs.iter().copied())
                .into_iter()
                .filter(|g| g[0].job_id != id && unlogged(g))
                .min_by_key(|g| e.rank(g));
        }
        // A mode-wide candidate is conclusive only when unique at the best tier.
        if actual.is_none() && (left.is_some() || rec.is_empty()) {
            let mut tiers: BTreeMap<u8, Vec<Group>> = BTreeMap::new();
            for g in group(mode) {
                let jid = &g[0].job_id;
                if jid == id || !unlogged(&g) {
                    continue;
                }
                let tier = if e.owner(&g) {
                    u8::from(reviewer && !e.inspects(&g))
                } else if reviewer
                    && e.workers.is_empty()
                    && e.inspects(&g)
                    && e.prior(jid).next().is_none()
                {
                    2
                } else {
                    continue;
                };
                tiers.entry(tier).or_default().push(g)
            }
            if let Some(mut best) = tiers.into_values().next().filter(|v| v.len() == 1) {
                actual = best.pop()
            }
        }
        if let Some(g) = actual {
            let tn = title(g[0]);
            let correct = &g[0].job_id;
            if !raw.is_empty() && !task_names_match(&b.job_name, tn) {
                if id != correct {
                    return format!(
                        "{side} · Sai Task & ID Job: '{raw}' ({}) → '{tn}' ({correct}, {})",
                        or(id, "(trống)"),
                        label(&g)
                    );
                }
                return format!("{side} · Sai Task: '{raw}' → '{tn}' (Job {correct})");
            }
            return wrong_id(side, id, &g, tn);
        }
        if let Some(n) = left {
            return exhausted_msg(side, or(&raw, or(&rec[0].task_name, &task)), &rec, n);
        }
        if jobs.is_empty() {
            return String::new();
        }
        e.fallback(
            side,
            id,
            or(&jobs[0].task_name, or(&raw, &task)),
            &rec,
            &jobs,
        )
    }
    pub fn diagnose_review_dist(&self, r: &Review, wb: Option<&Block>, base: &str) -> String {
        let Some((a, z)) = r.range() else {
            return String::new();
        };
        let id = &r.job_id;
        if id.is_empty() || self.sheets.is_empty() {
            return String::new();
        }
        let span = ordered(a, z);
        let e = Evidence {
            span,
            workers: HashSet::from([r.worker_key.as_str()]),
            inspector: None,
            person: &r.worker_key,
            history: self.history(base),
            exclude: wb,
        };
        let pref = wb.map(|b| clean_job_name(&b.job_name)).unwrap_or_default();
        let rec = self.by_id(id, base, &pref, &e);
        if covers(&rec, span) {
            return String::new();
        }
        if let Some(w) = wb.filter(|w| !w.job_id.is_empty() && w.job_id != *id) {
            let jobs = self.by_name(&w.job_name, base);
            let g = if jobs.is_empty() {
                self.by_id(&w.job_id, base, "", &e)
            } else {
                group(jobs.into_iter().filter(|j| j.job_id == w.job_id))
                    .into_iter()
                    .find(|g| covers(g, span))
                    .unwrap_or_default()
            };
            if covers(&g, span) {
                return wrong_id("Review", id, &g, title(g[0]));
            }
        }
        if let Some(left) = e.exhausted(&rec, r.frames) {
            let mode = self.mode(base);
            if !mode.is_empty() {
                let mut options = group(mode).into_iter().filter(|g| {
                    g[0].job_id != *id
                        && covers(g, span)
                        && e.owner(g)
                        && !e.range_already_logged_on_job(&g[0].job_id)
                });
                if let (Some(g), None) = (options.next(), options.next()) {
                    return wrong_id("Review", id, &g, title(g[0]));
                }
                return exhausted_msg("Review", or(&rec[0].task_name, base), &rec, left);
            }
        }
        let jobs = self.same_task(&rec);
        if jobs.is_empty() {
            return String::new();
        }
        e.fallback("Review", id, or(&jobs[0].task_name, base), &rec, &jobs)
    }
}
