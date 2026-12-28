//! Run on hosted CI with PowerShell. Use synthetic data and an isolated folder.
#[test]
fn portable_update_recovery() {
    if std::env::var_os("GITHUB_ACTIONS").is_none() {
        return;
    }
    let scratch = tempfile::tempdir().unwrap();
    let script =
        std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../tests/portable-update.ps1");
    let result = std::process::Command::new("pwsh")
        .args(["-NoProfile", "-NonInteractive", "-File"])
        .arg(script)
        .arg(scratch.path())
        .status()
        .expect("PowerShell is required on the CI runner");
    assert!(result.success(), "Update regression suite failed");
}
