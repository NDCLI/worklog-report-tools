use report_core::{parser::load_dataset, Result};
fn main() -> Result<()> {
    let args: Vec<_> = std::env::args().skip(1).collect();
    if args.len() < 3 {
        return Err("Expected worklog rework distribution paths".into());
    }
    let data = load_dataset(&args[0], &args[1], &args[2], false)?;
    serde_json::to_writer(std::io::stdout().lock(), &data)?;
    Ok(())
}
