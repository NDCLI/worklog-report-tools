//! Portable report engine shared by Tauri and the parity CLI.
pub const VERSION: &str = env!("CARGO_PKG_VERSION");
pub mod cache;
pub mod models;
pub mod normalize;
pub mod parser;
pub mod xml_xlsx;

pub type Result<T> = std::result::Result<T, Box<dyn std::error::Error + Send + Sync>>;
pub mod audit;
pub mod exporter;
pub mod report;
