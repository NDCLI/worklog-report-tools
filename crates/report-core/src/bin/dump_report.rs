use report_core::{parser::load_dataset, report::build_report, Result};
use std::io::{BufWriter, Write};
fn main() -> Result<()> {
    let args: Vec<_> = std::env::args().skip(1).collect();
    if args.len() < 3 || !(args.len() - 3).is_multiple_of(2) {
        return Err("Expected worklog rework distribution [start end ...]".into());
    }
    let data = load_dataset(&args[0], &args[1], &args[2], false)?;
    let mut out = BufWriter::new(std::io::stdout().lock());
    serde_json::to_writer(&mut out, &data)?;
    writeln!(out)?;
    for pair in args[3..].as_chunks::<2>().0 {
        for mode in ["rework", "worklog"] {
            let report = build_report(
                &data,
                pair[0].parse()?,
                pair[1].parse()?,
                &Default::default(),
                mode,
            );
            serde_json::to_writer(&mut out, &report)?;
            writeln!(out)?;
        }
    }
    out.flush()?;
    Ok(())
}
