use std::path::{Path, PathBuf};
use std::sync::Mutex;

use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};
use rand::RngCore;
use sha2::{Digest, Sha512};

use tauri::ipc::{InvokeBody, Request, Response};
use tauri::menu::{MenuBuilder, MenuItemBuilder, PredefinedMenuItem, SubmenuBuilder};
use tauri::{AppHandle, Emitter, Manager, State};

mod backups;
mod files;
mod inspect;

#[derive(Default)]
pub struct PendingOpens(pub Mutex<Vec<String>>);

fn is_supported(path: &str) -> bool {
    let ext = Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    matches!(ext.as_str(), "xlsx" | "xls" | "csv" | "tsv")
}

fn queue_open(app: &AppHandle, raw: &str) {
    if raw.is_empty() || raw.starts_with('-') {
        return;
    }
    // Windows 传参可能带引号
    let trimmed = raw.trim_matches('"');
    if !is_supported(trimmed) {
        return;
    }
    let path = PathBuf::from(trimmed);
    if !path.is_file() {
        return;
    }
    let path = path.to_string_lossy().to_string();
    {
        let state = app.state::<PendingOpens>();
        let mut queue = state.0.lock().unwrap();
        if queue.iter().any(|p| p == &path) {
            return;
        }
        queue.push(path.clone());
    }
    let _ = app.emit("open-file", path);
}

fn focus_main(app: &AppHandle) {
    if let Some(window) = app.get_webview_window("main") {
        let _ = window.unminimize();
        let _ = window.show();
        let _ = window.set_focus();
    }
}

/// 原生菜单只负责转发动作，具体行为（保存确认、关闭保护）仍在前端。
fn setup_menu(app: &tauri::App) -> tauri::Result<()> {
    let new_doc = MenuItemBuilder::with_id("new", "新建").build(app)?;
    let open = MenuItemBuilder::with_id("open", "打开…").build(app)?;
    let save = MenuItemBuilder::with_id("save", "保存").build(app)?;
    let save_as = MenuItemBuilder::with_id("save-as", "另存为…").build(app)?;
    let rename = MenuItemBuilder::with_id("rename", "重命名…").build(app)?;
    let close_doc = MenuItemBuilder::with_id("close", "关闭文档").build(app)?;
    let close_all = MenuItemBuilder::with_id("close-all", "关闭全部文档").build(app)?;
    let undo = MenuItemBuilder::with_id("undo", "撤销").build(app)?;
    let redo = MenuItemBuilder::with_id("redo", "重做").build(app)?;
    let find = MenuItemBuilder::with_id("find", "查找…").build(app)?;
    let about = MenuItemBuilder::with_id("about", "关于轻表").build(app)?;
    let quit = MenuItemBuilder::with_id("quit", "退出轻表").build(app)?;
    // 保留系统剪贴板快捷键（C / V / X / A）
    let cut = PredefinedMenuItem::cut(app, Some("剪切"))?;
    let copy = PredefinedMenuItem::copy(app, Some("复制"))?;
    let paste = PredefinedMenuItem::paste(app, Some("粘贴"))?;
    let select_all = PredefinedMenuItem::select_all(app, Some("全选"))?;
    let close_window = PredefinedMenuItem::close_window(app, Some("关闭窗口"))?;

    let app_menu = SubmenuBuilder::new(app, "QuickSheet")
        .item(&about)
        .separator()
        .item(&quit)
        .build()?;
    let file = SubmenuBuilder::new(app, "文件")
        .items(&[&new_doc, &open])
        .separator()
        .items(&[&save, &save_as, &rename])
        .separator()
        .items(&[&close_doc, &close_all, &close_window])
        .build()?;
    let edit = SubmenuBuilder::new(app, "编辑")
        .items(&[&undo, &redo])
        .separator()
        .items(&[&cut, &copy, &paste, &select_all])
        .separator()
        .item(&find)
        .build()?;

    let menu = MenuBuilder::new(app).items(&[&app_menu, &file, &edit]).build()?;
    app.set_menu(menu)?;
    Ok(())
}

fn header<'a>(request: &'a Request<'_>, name: &str) -> Option<&'a str> {
    request.headers().get(name).and_then(|v| v.to_str().ok())
}

fn encode_body(raw: &[u8], encoding: &str) -> Result<Vec<u8>, String> {
    match encoding {
        "" | "binary" | "utf-8" => Ok(raw.to_vec()),
        "utf-8-bom" => {
            let mut out = Vec::with_capacity(raw.len() + 3);
            out.extend_from_slice(&[0xEF, 0xBB, 0xBF]);
            out.extend_from_slice(raw);
            Ok(out)
        }
        "gbk" | "gb18030" => {
            let text =
                std::str::from_utf8(raw).map_err(|_| "待保存文本不是有效 UTF-8".to_string())?;
            let (encoded, _, _) = encoding_rs::GB18030.encode(text);
            Ok(encoded.into_owned())
        }
        "utf-16le" => {
            let text =
                std::str::from_utf8(raw).map_err(|_| "待保存文本不是有效 UTF-8".to_string())?;
            // encoding_rs 对 UTF-16 编码会自动加 BOM
            Ok(encoding_rs::UTF_16LE.encode(text).0.into_owned())
        }
        "utf-16be" => {
            let text =
                std::str::from_utf8(raw).map_err(|_| "待保存文本不是有效 UTF-8".to_string())?;
            Ok(encoding_rs::UTF_16BE.encode(text).0.into_owned())
        }
        other => Err(format!("不支持的保存编码：{other}")),
    }
}

#[tauri::command]
fn read_file(path: String) -> Result<Response, String> {
    let bytes = std::fs::read(&path).map_err(|e| format!("读取文件失败：{e}"))?;
    Ok(Response::new(bytes))
}

#[tauri::command]
fn read_text_file(path: String) -> Result<files::TextFile, String> {
    files::read_text_file(Path::new(&path))
}

#[tauri::command]
fn inspect_xlsx(path: String) -> Result<inspect::InspectResult, String> {
    inspect::inspect_xlsx(Path::new(&path))
}

/// 原始字节走 body，路径/编码/备份开关走 headers（与 Tauri fs 插件同款做法）
#[tauri::command]
fn save_file(app: AppHandle, request: Request<'_>) -> Result<backups::SaveResult, String> {
    let encoded_path = header(&request, "path").ok_or_else(|| "缺少 path 头".to_string())?;
    let path = percent_encoding::percent_decode_str(encoded_path)
        .decode_utf8()
        .map_err(|_| "path 头编码无效".to_string())?
        .to_string();
    let encoding = header(&request, "encoding").unwrap_or("");
    let backup = header(&request, "backup").map(|v| v != "0").unwrap_or(true);

    let raw = match request.body() {
        InvokeBody::Raw(bytes) => bytes.clone(),
        _ => return Err("保存数据格式错误：需要原始字节 body".into()),
    };
    let bytes = encode_body(&raw, encoding)?;
    backups::save_with_backup(&app, Path::new(&path), &bytes, backup)
}

#[tauri::command]
fn list_backups(app: AppHandle, path: String) -> Result<Vec<backups::BackupEntry>, String> {
    backups::list_backups(&app, &path)
}

#[tauri::command]
fn restore_backup(app: AppHandle, id: String) -> Result<backups::SaveResult, String> {
    backups::restore_backup(&app, &id)
}

#[tauri::command]
fn rename_file(from: String, to: String) -> Result<(), String> {
    let from_path = PathBuf::from(&from);
    let to_path = PathBuf::from(&to);
    if !from_path.is_file() {
        return Err("原文件不存在，无法重命名".into());
    }
    let from_parent = from_path
        .parent()
        .ok_or_else(|| "无法确定原文件所在目录".to_string())?;
    let to_parent = to_path
        .parent()
        .ok_or_else(|| "无法确定目标文件所在目录".to_string())?;
    let from_dir = std::fs::canonicalize(from_parent).map_err(|e| format!("读取原目录失败：{e}"))?;
    let to_dir = std::fs::canonicalize(to_parent).map_err(|e| format!("读取目标目录失败：{e}"))?;
    if from_dir != to_dir {
        return Err("只能在原文件所在目录内重命名".into());
    }
    let name = to_path
        .file_name()
        .map(|n| n.to_string_lossy().trim().to_string())
        .unwrap_or_default();
    if name.is_empty() || name == "." || name == ".." {
        return Err("文件名不能为空".into());
    }
    if to_path.exists() {
        return Err("目标文件已存在，请换一个名称".into());
    }
    let ext_of = |path: &Path| {
        path.extension()
            .and_then(|e| e.to_str())
            .unwrap_or("")
            .to_ascii_lowercase()
    };
    if ext_of(&from_path) != ext_of(&to_path) {
        return Err("重命名需要保留原扩展名".into());
    }
    std::fs::rename(&from_path, &to_path).map_err(|e| format!("重命名失败：{e}"))
}

fn excel_password_hash(password: &str, salt: &[u8], spin_count: u32) -> String {
    let mut hasher = Sha512::new();
    hasher.update(salt);
    let mut password_bytes = Vec::with_capacity(password.len() * 2);
    for unit in password.encode_utf16() {
        password_bytes.extend_from_slice(&unit.to_le_bytes());
    }
    hasher.update(&password_bytes);
    let mut key = hasher.finalize().to_vec();
    for i in 0..spin_count {
        let mut round = Sha512::new();
        round.update(&key);
        round.update((i as u32).to_le_bytes());
        key = round.finalize().to_vec();
    }
    BASE64.encode(key)
}

/// 生成与 Excel 兼容的 sheetProtection 字段（SHA-512 + 随机 salt + spinCount）
#[tauri::command]
fn hash_sheet_password(password: String) -> serde_json::Value {
    let mut salt = [0u8; 16];
    rand::thread_rng().fill_bytes(&mut salt);
    let spin_count: u32 = 100000;
    let hash = excel_password_hash(&password, &salt, spin_count);
    serde_json::json!({
        "sheet": true,
        "algorithmName": "SHA-512",
        "hashValue": hash,
        "saltValue": BASE64.encode(salt),
        "spinCount": spin_count,
    })
}

#[tauri::command]
fn verify_sheet_password(raw: serde_json::Value, password: String) -> Result<bool, String> {
    let algorithm = raw
        .get("algorithmName")
        .and_then(|v| v.as_str())
        .unwrap_or("");
    let salt = raw.get("saltValue").and_then(|v| v.as_str());
    let expected = raw.get("hashValue").and_then(|v| v.as_str());
    let spin_count = raw.get("spinCount").and_then(|v| v.as_u64());
    let (Some(salt), Some(expected), Some(spin_count)) = (salt, expected, spin_count) else {
        return Err("该工作表使用旧版保护密码，暂不能在本工具内撤销，请用 Excel 处理".into());
    };
    if !algorithm.is_empty() && !algorithm.eq_ignore_ascii_case("SHA-512") {
        return Err(format!("不支持的保护算法：{algorithm}"));
    }
    let salt = BASE64
        .decode(salt)
        .map_err(|_| "工作表保护数据损坏".to_string())?;
    let actual = excel_password_hash(&password, &salt, spin_count as u32);
    Ok(actual == expected)
}

#[tauri::command]
fn take_pending_opens(state: State<'_, PendingOpens>) -> Vec<String> {
    let mut queue = state.0.lock().unwrap();
    std::mem::take(&mut *queue)
}

#[tauri::command]
fn app_version(app: AppHandle) -> String {
    app.package_info().version.to_string()
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_single_instance::init(|app, argv, _cwd| {
            focus_main(app);
            for arg in argv.iter().skip(1) {
                queue_open(app, arg);
            }
        }))
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .plugin(tauri_plugin_store::Builder::default().build())
        .plugin(tauri_plugin_updater::Builder::new().build())
        .plugin(tauri_plugin_process::init())
        .manage(PendingOpens::default())
        .invoke_handler(tauri::generate_handler![
            read_file,
            read_text_file,
            inspect_xlsx,
            save_file,
            rename_file,
            hash_sheet_password,
            verify_sheet_password,
            list_backups,
            restore_backup,
            take_pending_opens,
            app_version
        ])
        .setup(|app| {
            setup_menu(app)?;
            // 冷启动时命令行带路径（Windows/Linux 文件关联，以及开发者手动传参）
            for arg in std::env::args().skip(1) {
                queue_open(app.handle(), &arg);
            }
            Ok(())
        })
        .on_menu_event(|app, event| {
            let id = event.id().as_ref();
            if id == "quit" {
                let _ = app.emit("menu-quit", ());
            } else {
                let _ = app.emit("menu-action", id);
            }
        })
        .build(tauri::generate_context!())
        .expect("启动 QuickSheet 失败")
        .run(|app, event| {
            #[cfg(target_os = "macos")]
            {
                if let tauri::RunEvent::Opened { urls } = event {
                    for url in urls {
                        if let Ok(path) = url.to_file_path() {
                            queue_open(app, &path.to_string_lossy());
                        }
                    }
                }
            }
            #[cfg(not(target_os = "macos"))]
            {
                let _ = (app, event);
            }
        });
}

#[cfg(test)]
mod tests {
    use super::{encode_body, excel_password_hash};
    use base64::Engine as _;

    #[test]
    fn encodes_gbk() {
        let out = encode_body("中文".as_bytes(), "gb18030").unwrap();
        let (text, _, _) = encoding_rs::GB18030.decode(&out);
        assert_eq!(text, "中文");
    }

    #[test]
    fn adds_utf8_bom() {
        let out = encode_body(b"abc", "utf-8-bom").unwrap();
        assert_eq!(&out[..3], &[0xEF, 0xBB, 0xBF]);
    }

    #[test]
    fn password_hash_matches_exceljs() {
        // 与 ExcelJS Encryptor.convertPasswordToHash 的固定向量一致
        let salt = [0u8; 16];
        assert_eq!(
            excel_password_hash("123", &salt, 1000),
            "TMmym/7EKzP+x677T4A+umYJBqmKust0c984tIv9PzaFB6msdXBdiUpds/UWlzMovn+Uo1rKpdRNvVA6AldrCw=="
        );
        let salt = base64::engine::general_purpose::STANDARD
            .decode("AAAAAAAAAAAAAAAAAAAAAA==")
            .unwrap();
        assert_eq!(
            excel_password_hash("password", &salt, 100000),
            "qd8sMcwp/cRqmrVv2Az3F/5D2ZnRl6tGb3f/80S1TxiEVka5FGqNpUoZD6F0SrQUEzFvXJBzuEAQEFaPzvU4mg=="
        );
    }

    #[test]
    fn password_hash_handles_unicode() {
        // UTF-16LE 编码的非 ASCII 密码
        assert_eq!(
            excel_password_hash("密码", &[0u8; 16], 1),
            "SgPrgr3CV0/t6eItkwVOv1jwSlnNtARjpXqoF0k33TTGwCmLYeB1J7gmTRrd59RTWKffOR9vZvkDcd19+1IiDA=="
        );
    }
}