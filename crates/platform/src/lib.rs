//! FormatName 的平台层。
//!
//! 这里承担**全部**平台差异与文件 IO：数据目录解析、状态文件（revision + 锁 + 原子写）、
//! 列目录、重命名（两阶段 + manifest）、撤销、安装版探测、产物下载链接。
//!
//! 硬约束（见 AGENTS.md §1）：
//! - 领域规则一律来自 `formatname-core`，本 crate 不重复实现规则；
//! - 平台差异只允许出现在本 crate；
//! - 不联网（除了拼出「下载链接」这种给用户点开的字符串）。

pub mod data_dir;
pub mod discovery;
pub mod listing;
pub mod release_assets;
pub mod rename;
pub mod settings;
pub mod state;

pub use data_dir::{data_dir, DataDirSource};
pub use discovery::{detect_app, DetectedApp};
pub use listing::{list_folder, ListOptions, SortOrder};
pub use rename::{rename_files, undo_rename, RenameOutcome};
pub use settings::{load_settings, save_settings, Settings};
pub use state::{load_state, save_state, StateError, StateSource};
