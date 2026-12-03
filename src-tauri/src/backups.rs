use std::path::{Path, PathBuf};

use serde::{Deserialize, Serialize};
use tauri::{AppHandle, Manager};

use crate::files::atomic_write;

const KEEP_PER_PATH: usize = 10;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BackupEntry {
    pub id: String,
    pub original_path: String,
    pub file_name: String,
    pub created_at: u64,
    pub size: u64,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SaveResult {
    pub backup: Option<BackupEntry>,
    pub path: String,
    pub bytes_written: usize,
}

fn backup_dir(app: &AppHandle) -> Result<PathBuf, String> {
    let dir = app
        .path()
        .app_data_dir()
        .map_err(|e| format!("无法定位应用数据目录：{e}"))?
        .join("backups");
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建备份目录失败：{e}"))?;
    Ok(dir)
}

fn manifest_path(app: &AppHandle) -> Result<PathBuf, String> {
    Ok(backup_dir(app)?.join("manifest.json"))
}

fn read_manifest(app: &AppHandle) -> Vec<BackupEntry> {
    let path = match manifest_path(app) {
        Ok(p) => p,
        Err(_) => return Vec::new(),
    };
    let Ok(text) = std::fs::read_to_string(&path) else {
        return Vec::new();
    };
    serde_json::from_str::<Vec<BackupEntry>>(&text).unwrap_or_default()
}

fn write_manifest(app: &AppHandle, entries: &[BackupEntry]) -> Result<(), String> {
    let path = manifest_path(app)?;
    let json = serde_json::to_vec_pretty(entries).map_err(|e| format!("备份索引序列化失败：{e}"))?;
    atomic_write(&path, &json)
}

fn now_ms() -> u64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_millis() as u64)
        .unwrap_or(0)
}

fn sanitize(name: &str) -> String {
    let mut out = String::with_capacity(name.len());
    for ch in name.chars() {
        if ch.is_ascii_alphanumeric() || ch == '.' || ch == '-' || ch == '_' {
            out.push(ch);
        } else {
            out.push('_');
        }
    }
    if out.is_empty() {
        "file".into()
    } else {
        out
    }
}

/// 为即将被覆盖的文件创建备份。失败时返回 Err，调用方必须中止保存。
pub fn create_backup(app: &AppHandle, target: &Path) -> Result<BackupEntry, String> {
    if !target.exists() {
        return Err("内部错误：目标文件不存在，无法备份".into());
    }
    let dir = backup_dir(app)?;
    let original_path = target.to_string_lossy().to_string();
    let source_name = target
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("file");
    let safe = sanitize(source_name);
    let ts = now_ms();

    let mut file_name = format!("{ts}-{safe}");
    let mut backup_file = dir.join(&file_name);
    let mut n = 1;
    while backup_file.exists() {
        file_name = format!("{ts}-{n}-{safe}");
        backup_file = dir.join(&file_name);
        n += 1;
    }

    std::fs::copy(target, &backup_file).map_err(|e| format!("备份原文件失败：{e}"))?;

    let size = std::fs::metadata(&backup_file).map(|m| m.len()).unwrap_or(0);
    let entry = BackupEntry {
        id: file_name.clone(),
        original_path,
        file_name,
        created_at: ts,
        size,
    };

    let mut entries = read_manifest(app);
    entries.push(entry.clone());

    // 同一路径只保留最近 N 份
    entries.sort_by(|a, b| b.created_at.cmp(&a.created_at));
    let mut seen = 0usize;
    let mut kept: Vec<BackupEntry> = Vec::with_capacity(entries.len());
    for e in entries {
        if e.original_path == entry.original_path {
            seen += 1;
            if seen > KEEP_PER_PATH {
                let _ = std::fs::remove_file(dir.join(&e.file_name));
                continue;
            }
        }
        kept.push(e);
    }

    if let Err(e) = write_manifest(app, &kept) {
        let _ = std::fs::remove_file(&backup_file);
        return Err(e);
    }
    Ok(entry)
}

pub fn save_with_backup(
    app: &AppHandle,
    path: &Path,
    bytes: &[u8],
    backup: bool,
) -> Result<SaveResult, String> {
    let backup_entry = if backup && path.exists() {
        Some(create_backup(app, path)?)
    } else {
        None
    };

    atomic_write(path, bytes)?;

    Ok(SaveResult {
        backup: backup_entry,
        path: path.to_string_lossy().to_string(),
        bytes_written: bytes.len(),
    })
}

pub fn list_backups(app: &AppHandle, original_path: &str) -> Result<Vec<BackupEntry>, String> {
    let mut entries: Vec<BackupEntry> = read_manifest(app)
        .into_iter()
        .filter(|e| e.original_path == original_path)
        .collect();
    entries.sort_by(|a, b| b.created_at.cmp(&a.created_at));
    Ok(entries)
}

pub fn restore_backup(app: &AppHandle, id: &str) -> Result<SaveResult, String> {
    let dir = backup_dir(app)?;
    let entries = read_manifest(app);
    let entry = entries
        .iter()
        .find(|e| e.id == id)
        .ok_or_else(|| "找不到该备份记录".to_string())?
        .clone();

    let backup_file = dir.join(&entry.file_name);
    let bytes = std::fs::read(&backup_file).map_err(|e| format!("读取备份失败：{e}"))?;
    let target = PathBuf::from(&entry.original_path);

    let safety = if target.exists() {
        Some(create_backup(app, &target)?)
    } else {
        None
    };

    atomic_write(&target, &bytes)?;

    Ok(SaveResult {
        backup: safety,
        path: entry.original_path,
        bytes_written: bytes.len(),
    })
}

#[cfg(test)]
mod tests {
    use super::sanitize;

    #[test]
    fn sanitizes_names() {
        assert_eq!(sanitize("销售 报表.xlsx"), "_____.xlsx");
        assert!(sanitize("../../etc/passwd").chars().all(|c| c != '/'));
    }
}