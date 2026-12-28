# Report Tools

Report Tools is a portable Windows application for annotation and inspection reports. It reads Work Log, Inspection & Rework and Distribution workbooks, matches jobs and frame ranges, and exports an Excel workbook with editable inputs and live formulas.

[Hướng dẫn sử dụng bằng tiếng Việt](Huong_dan_su_dung.md) · [Releases](https://github.com/NDCLI/worklog-report-tools/releases) · [Python v2.20 archive](https://github.com/NDCLI/worklog-report-tools/tree/v2.20)

## Run on Windows

Download `ReportTools.exe` and `ReportTools.exe.sha256` from the same release. Verify the download in PowerShell in the download folder.

```powershell
$expected = ((Get-Content -LiteralPath .\ReportTools.exe.sha256 -Raw).Trim() -split '\s+')[0]
if ((Get-FileHash -LiteralPath .\ReportTools.exe -Algorithm SHA256).Hash -ne $expected) {
    throw 'Checksum mismatch'
}
```

Keep the executable in a writable folder. The interface uses Microsoft Edge WebView2 Runtime. The application runs without a Python, Node or Rust installation. Microsoft Excel is useful for recalculating and inspecting exported reports.

The update check reads the latest stable release. A preview such as `v3.0.0-rc.1` is an opt-in download. The Windows updater checks the asset name, length, SHA-256 and PE header before replacement. Keep the executable name `ReportTools.exe` when upgrading from Python.

## Data and privacy

- Select local Excel files, a synced OneDrive folder or SharePoint. Sign in directly in the Microsoft window.
- Settings and the SharePoint cache use the existing `%APPDATA%\WorklogReportPro` directory. The Rust parser uses `parsed_cache_rs`. WebView2 uses `sp_web_profile_v2` for SharePoint.
- Treat cached workbooks, settings, sign-in data and exports as private. Keep them out of Git, issues, screenshots and build artifacts. Only synthetic inputs from `tests/fixtures` belong in CI.

## How it is built

| Path | Responsibility |
| --- | --- |
| `crates/report-core` | XLSX parsing, notes, audits, report aggregation, Excel export |
| `crates/report-sync` | OneDrive discovery, HTTP metadata, range downloads and cache replacement |
| `src-tauri` | Windows host, native file pickers, SharePoint login, settings and updates |
| `src-ui` | Svelte 5, TypeScript and Vite |
| [tests](tests/README.md) | Synthetic fixtures and offline comparison with Python v2.20 |

[CI](.github/workflows/ci.yml) checks formatting, Clippy, Rust tests, frontend types, a Chromium interaction test with simulated desktop calls, and the Windows host. [Portable release](.github/workflows/release.yml) runs CI again, embeds the frontend, checks the executable on Windows with `--self-check`, and publishes the executable, checksum and build provenance. The release profile uses Cargo size optimizations without UPX.

Use GitHub Actions for builds. The offline comparison and desktop acceptance checks use downloaded Windows artifacts. A stable release requires an accepted commit on `main`. Keep tag `v2.20` available for rollback.
