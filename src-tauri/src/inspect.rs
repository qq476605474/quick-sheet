use std::collections::BTreeSet;
use std::fs::File;
use std::io::BufReader;
use std::path::Path;

use serde::Serialize;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct InspectResult {
    pub size: u64,
    /// 会被 ExcelJS 重写丢失、需要提示用户的功能名称
    pub lossy_features: Vec<String>,
}

/// 只读取 zip 中央目录，不解压内容。
pub fn inspect_xlsx(path: &Path) -> Result<InspectResult, String> {
    let f = File::open(path).map_err(|e| format!("打开文件失败：{e}"))?;
    let size = f.metadata().map(|m| m.len()).unwrap_or(0);
    let reader = BufReader::new(f);
    let mut zip = zip::ZipArchive::new(reader)
        .map_err(|e| format!("无法解析 xlsx（可能已加密或文件损坏）：{e}"))?;

    let mut flags = BTreeSet::new();
    for i in 0..zip.len() {
        let Ok(entry) = zip.by_index(i) else {
            continue;
        };
        let name = entry.name();
        if name.starts_with("xl/charts/") {
            flags.insert("图表");
        } else if name.starts_with("xl/pivotTables/") || name.starts_with("xl/pivotCache/") {
            flags.insert("透视表");
        } else if name.starts_with("xl/media/") {
            flags.insert("图片");
        } else if name.starts_with("xl/drawings/") {
            flags.insert("图形对象");
        } else if name.starts_with("xl/vbaProject.bin") || name.starts_with("xl/vba/") {
            flags.insert("宏（VBA）");
        } else if name.starts_with("xl/slicers/") {
            flags.insert("切片器");
        } else if name.starts_with("xl/timelines/") {
            flags.insert("时间线");
        } else if name.starts_with("xl/externalLinks/") {
            flags.insert("外部链接");
        } else if name.starts_with("xl/tables/") {
            flags.insert("表格对象");
        } else if name.starts_with("xl/threadedComments/") {
            flags.insert("新式批注");
        }
    }

    Ok(InspectResult {
        size,
        lossy_features: flags.into_iter().map(|s| s.to_string()).collect(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn flags_chart_entries() {
        let path = std::env::temp_dir().join("quick-sheet-inspect-test.xlsx");
        {
            let f = File::create(&path).unwrap();
            let mut zip = zip::ZipWriter::new(f);
            let opts: zip::write::SimpleFileOptions = Default::default();
            zip.start_file("xl/workbook.xml", opts).unwrap();
            zip.write_all(b"<workbook/>").unwrap();
            zip.start_file("xl/charts/chart1.xml", opts).unwrap();
            zip.write_all(b"<chart/>").unwrap();
            zip.finish().unwrap();
        }
        let r = inspect_xlsx(&path).unwrap();
        assert!(r.lossy_features.iter().any(|f| f == "图表"));
        let _ = std::fs::remove_file(path);
    }
}