//! Data sources for ReportTools. Session cookies stay in the native process.
pub mod defaults;
pub mod onedrive;
pub mod profile;
pub mod sharepoint;
pub type Result<T> = std::result::Result<T, Box<dyn std::error::Error + Send + Sync>>;
