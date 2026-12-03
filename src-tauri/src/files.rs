use std::path::Path;

use serde::Serialize;

#[derive(Debug, Serialize)]
pub struct TextFile {
    pub text: String,
    pub encoding: String,
}

pub fn read_text_file(path: &Path) -> Result<TextFile, String> {
    let bytes = std::fs::read(path).map_err(|e| format!("读取文件失败：{e}"))?;
    Ok(decode_text(&bytes))
}

/// BOM / UTF-8 / GB18030(GBK 超集) 检测。返回的 encoding 会原样传回保存命令。
pub fn decode_text(bytes: &[u8]) -> TextFile {
    if bytes.starts_with(&[0xEF, 0xBB, 0xBF]) {
        let text = String::from_utf8_lossy(&bytes[3..]).into_owned();
        return TextFile {
            text,
            encoding: "utf-8-bom".into(),
        };
    }
    if bytes.starts_with(&[0xFF, 0xFE]) {
        let (text, _, _) = encoding_rs::UTF_16LE.decode(&bytes[2..]);
        return TextFile {
            text: text.into_owned(),
            encoding: "utf-16le".into(),
        };
    }
    if bytes.starts_with(&[0xFE, 0xFF]) {
        let (text, _, _) = encoding_rs::UTF_16BE.decode(&bytes[2..]);
        return TextFile {
            text: text.into_owned(),
            encoding: "utf-16be".into(),
        };
    }
    match std::str::from_utf8(bytes) {
        Ok(text) => TextFile {
            text: text.to_string(),
            encoding: "utf-8".into(),
        },
        Err(_) => {
            let (text, _, _) = encoding_rs::GB18030.decode(bytes);
            TextFile {
                text: text.into_owned(),
                encoding: "gb18030".into(),
            }
        }
    }
}

pub fn atomic_write(target: &Path, bytes: &[u8]) -> Result<(), String> {
    let parent = target.parent().ok_or_else(|| "目标路径无效".to_string())?;
    if !parent.exists() {
        return Err(format!("目标目录不存在：{}", parent.display()));
    }
    let file_name = target
        .file_name()
        .and_then(|s| s.to_str())
        .unwrap_or("quicksheet");
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    let tmp = parent.join(format!(
        ".{}.tmp-{}-{}",
        file_name,
        std::process::id(),
        stamp
    ));

    let write_result = (|| -> std::io::Result<()> {
        use std::io::Write;
        let mut f = std::fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&tmp)?;
        f.write_all(bytes)?;
        f.sync_all()?;
        Ok(())
    })();

    if let Err(e) = write_result {
        let _ = std::fs::remove_file(&tmp);
        return Err(format!("写入临时文件失败：{e}"));
    }

    // 保留原文件权限（例如可执行位、只读位）
    if let Ok(meta) = std::fs::metadata(target) {
        let _ = std::fs::set_permissions(&tmp, meta.permissions());
    }

    if let Err(e) = std::fs::rename(&tmp, target) {
        let _ = std::fs::remove_file(&tmp);
        return Err(format!("替换文件失败：{e}"));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn detects_utf8_bom() {
        let f = decode_text(&[0xEF, 0xBB, 0xBF, b'a', b'b']);
        assert_eq!(f.encoding, "utf-8-bom");
        assert_eq!(f.text, "ab");
    }

    #[test]
    fn fallbacks_to_gb18030() {
        let (bytes, _, _) = encoding_rs::GB18030.encode("中文");
        let f = decode_text(&bytes);
        assert_eq!(f.encoding, "gb18030");
        assert_eq!(f.text, "中文");
    }
}