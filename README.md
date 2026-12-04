# QuickSheet / 轻表

轻量级 Excel 查看与简单编辑桌面工具。启动快、体积小，用来替代「打开看一眼 / 改几个单元格 / 排一下序找数据」这类日常操作；需要图表、透视表等高级功能时再回到 Excel。

基于 Tauri 2 + Vue 3 + TypeScript，支持 macOS（Apple Silicon）、Windows（x64）与 Linux（x64）。

## 下载与安装

安装包由 GitHub Actions 自动构建，发布在仓库的 [Releases](https://github.com/qq476605474/quick-sheet/releases) 页面：

- **macOS（Apple Silicon）**：下载 `.dmg`。应用未签名，首次打开如提示「无法验证开发者」，请在 Finder 中右键应用选择「打开」。
- **Windows（x64）**：下载 `.exe`（NSIS 安装包），按向导完成安装。
- **Linux（x64）**：下载 `.deb`（Debian / Ubuntu）或 `.AppImage`（通用）。`.deb` 使用 `sudo apt install ./QuickSheet_*.deb` 安装；`.AppImage` 添加可执行权限后直接运行。

推送 `v*` 标签（如 `v1.1.0`）会触发三端构建，并创建一个包含全部安装包与 `latest.json` 的 **草稿 Release**，确认无误后手动发布即可。推送到 `main` 或提交 Pull Request 时也会构建并保留 Actions Artifacts。

应用内自带更新：启动时会在后台自动检查新版本，发现后提供「立即更新 / 忽略当前版本 / 稍后更新」；也可以在「文件 → 关于」里手动检查。更新包下载后会校验签名，再安装并自动重启。

## 功能

- 打开 `.xlsx`、`.xls`、`.csv`、`.tsv`，多工作表切换。
- **单窗口多文档**：新建（可先填写文件名并选择 .xlsx / .xls / .csv / .tsv 格式）、打开多个表格到顶部文档标签，标签显示文件名与未保存圆点，可切换、关闭、关闭全部、右键重命名。
- Excel 式绿色功能区（仅「文件」+「开始」）：剪贴板、字体、对齐方式、数字、单元格、编辑、排序和筛选、查找和选择；窄窗口下可横向滚动。
- 单元格编辑、复制/剪切/粘贴（内部剪贴板）、选择性粘贴（值/公式/格式/转置/运算）、撤销/重做、查找（⌘F，再次点击「查找」可收起，打开时按钮与「网格线」一样显示为开启状态）；查找命中会以黄色高亮标出，收起查找时高亮与对应的选中效果一并清除。顶部公式栏可查看/编辑完整内容，名称框与公式编辑区的高度可分别上下拖动调整。编辑单元格时按 Alt+Enter 或 Shift+Enter 可在单元格内换行，提交后自动为该单元格开启自动换行。
- 输入以 `=` 开头的公式时，可直接单击或拖动其他单元格，自动插入 `A1` / `A1:B2` 引用（网格内编辑与公式栏均支持）。
- 插入/删除行、列、单元格（右移/下移、左移/上移），弹窗中可输入数量（默认 1，最多 1000）；新建/重命名/删除/移动/复制/隐藏工作表。工作表被隐藏后，标签栏会出现「取消隐藏」按钮，也可从「格式 ▾ → 取消隐藏工作表…」恢复。
- 行高/列宽拖拽调整，也可在功能区对话框中精确设置。CSV/TSV 同样可调整，但尺寸只用于当前查看、不会写入 CSV；另存为 xlsx 时会随文件一并保存。
- 已用区域之外会预显示 50 行 / 至少 20 列（底色略暗，便于区分）；宽屏或缩小视图时会自动补足列数铺满可视宽度，避免右侧出现大片空白。点进去即可直接编辑，写入后自动扩展表格。有排序/筛选视图或超大文件分页时不预显示。
- 数字格式（常规、数值、百分比、货币、日期、文本等），功能区下拉会显示当前单元格的格式类型，文本格式可避免长编号/前导零被转成数值。
- 字体（字体、字号、粗体、斜体、下划线、删除线、颜色）、填充色、四边边框；清除格式与格式刷。填充/字体颜色与 Excel 一致：「默认」按钮直接应用上次使用的颜色，旁边箭头打开色板；上次颜色会被记住，也可「更多颜色…」自选。
- 水平对齐（左/中/右/常规）与垂直对齐（顶端/居中/底端/常规）；空白单元格也可预先设置格式。
- 合并单元格 / 拆分单元格；合并时只保留左上角的值，有内容覆盖时会先确认。
- 自动换行切换（默认关闭）、网格线显示/隐藏（默认显示）。
- 缩放：⌘/Ctrl + 滚轮 或底部按钮，普通滚轮保持滚动；一键恢复 100%。
- 整列/整行选择：点击列头/行头，Shift 或 ⌘/Ctrl 点击扩展为多列/多行，名称框显示 `B:D`、`2:5` 并可直接跳转。
- 单元格与工作表标签右键菜单（单元格菜单含插入/删除单元格、插入/删除行列、排序筛选、格式等；标签菜单含保护、隐藏、移动复制等）。
- 排序、筛选、显示公式；**排序和筛选只影响查看，保存时保持原行序和全部行**。
- 常用公式：四则运算、乘方、百分比、取模、比较运算；`SUM`、`AVERAGE`、`MAX`、`MIN`、`COUNT`、`COUNTA`、`MEDIAN`、`PRODUCT`、`ROUND`、`ROUNDUP`、`ROUNDDOWN`、`ABS`、`INT`、`TRUNC`、`MOD`、`POWER`、`SQRT`、`PI`、`IF`、`AND`、`OR`、`NOT`；支持 `A1`、`$A$1`、`A1:B2`、`A:A`、`1:3` 与跨表 `Sheet1!A1` 引用，编辑被引用单元格后自动重算。VLOOKUP 等复杂函数暂不计算，保留原文件缓存值（新输入时显示 `#NAME?`），保存后由 Excel 重算。
- 工作表保护：可设密码，保护状态真正写入 xlsx；本工具内禁止编辑被保护表，撤销需正确密码。
- 原地保存（⌘S）与另存为（⇧⌘S）；覆盖前自动备份上一版本。另存为新的 xlsx 副本后，当前标签会切换到新文件，后续保存直接写入新副本，不再改动原文件。旧版 `.xls` 同样可以原位保存，但每次保存会按当前内容重建工作簿，只能保留值、数字格式、合并和列宽（见下方保真边界）。
- 另存为时可转换格式：`.xlsx`、`.xls`（Excel 97-2003）、`.csv`、`.tsv`，以所选文件名扩展名为准。xlsx → csv/tsv/xls、xls → csv/tsv 属于「导出」，当前文档保持不变（CSV/TSV 只导出当前工作表；XLS 保留值、数字格式、合并和列宽，公式落为计算结果）；xls → xlsx 或 xls → xls、csv/tsv → xlsx 或 csv ↔ tsv 会真正切换当前文档的格式并沿用编码。
- 历史备份列表与一键恢复。
- 打开时检测图表、透视表、图片、VBA 等无法写回的内容，保存前明确警示，默认引导另存副本。
- 拖入文件打开、文件关联双击打开、单实例（再次打开文件时复用现有窗口）、关闭前未保存确认。
- **应用内更新**：启动后异步检查新版本，有更新时提示但不强制。可选「立即更新」（下载、校验签名、安装并自动重启）、「忽略当前版本」（同一版本不再自动提醒，仍可手动检查）或「稍后更新」（仅本次关闭，下次启动继续提醒）。版本号只在「关于」中显示，那里也可以手动检查更新。

## 快捷键

| 操作 | macOS | Windows / Linux |
| --- | --- | --- |
| 新建文档 | ⌘N | Ctrl+N |
| 打开 | ⌘O | Ctrl+O |
| 保存 | ⌘S | Ctrl+S |
| 另存为 | ⇧⌘S | Ctrl+Shift+S |
| 关闭当前文档 | ⌘W | Ctrl+W |
| 撤销 | ⌘Z | Ctrl+Z |
| 重做 | ⇧⌘Z | Ctrl+Shift+Z |
| 查找 | ⌘F | Ctrl+F |
| 单元格格式 | ⌘1 | Ctrl+1 |
| 缩放 | ⌘ + 滚轮 / ⌘+ / ⌘- / ⌘0 | Ctrl + 滚轮 / Ctrl+ / Ctrl- / Ctrl+0 |

## 开发

```bash
npm install
npm run fixtures      # 生成 fixtures/ 下的测试样例
npm run tauri dev     # 桌面应用
npm run dev           # 仅前端；浏览器中可加 ?mockTauri=1&file=basic.xlsx 走模拟 IPC
npm test              # Vitest
cargo test --manifest-path src-tauri/Cargo.toml
```

构建安装包：

```bash
# macOS：.app + .dmg
npm run tauri build -- --bundles app,dmg

# Windows：NSIS .exe
npm run tauri build -- --bundles nsis

# Linux：.deb + .AppImage
npm run tauri build -- --bundles deb,appimage
```

产物位于 `src-tauri/target/release/bundle/`：macOS 为 `macos/` 与 `dmg/`，Windows 为 `nsis/`，Linux 为 `deb/` 与 `appimage/`。

本地构建前置条件：

- **macOS**：Xcode Command Line Tools、Node.js 20+、Rust stable。
- **Windows**：Visual Studio Build Tools（含「使用 C++ 的桌面开发」）、WebView2、Node.js 20+、Rust stable（MSVC 工具链）。
- **Linux**：`libwebkit2gtk-4.1-dev`、`libayatana-appindicator3-dev`、`librsvg2-dev`、`patchelf`，以及 Node.js 20+、Rust stable。

仓库已配置 [`.github/workflows/build.yml`](.github/workflows/build.yml)：推送到 `main`、提交 PR 或推送 `v*` 标签时，会在 macOS / Windows / Linux 三个平台分别构建并上传安装包；标签构建还会生成草稿 Release。

应用内更新依赖 GitHub Releases：

- 更新地址为 `https://github.com/qq476605474/quick-sheet/releases/latest/download/latest.json`，由标签构建自动生成（含各平台安装包与签名）；因此仓库和 Release 必须保持公开，客户端才能匿名读取。
- 构建时通过仓库 Secrets 提供签名私钥：`TAURI_SIGNING_PRIVATE_KEY`（私钥内容）与 `TAURI_SIGNING_PRIVATE_KEY_PASSWORD`（私钥密码）。私钥与密码务必离线备份；丢失后已安装的客户端将无法再验证新版本签名，只能重新下载安装。
- 发布新版本时先更新 `package.json`、`src-tauri/Cargo.toml`、`src-tauri/tauri.conf.json` 中的版本号，再推送对应 `v*` 标签。

## 保真边界（请务必了解）

| 场景 | 行为 |
| --- | --- |
| 仅修改单元格 | 通过 ExcelJS 补丁写回，原有样式、数字格式、合并、列宽、公式等尽量保留 |
| 公式 | 常用公式在应用内计算并写入缓存结果，保存时同时写入公式和结果、设置打开时全量重算；不支持或无法解析的公式保留原文件缓存值，由 Excel 重算 |
| 字体 / 填充 / 边框 / 数字格式 / 对齐 / 自动换行 | 按单元格与具体属性（facet）补丁写入；未修改的字体主题、边框颜色等原文件属性保留 |
| 清除格式 | 删除该单元格的样式与数字格式并写回，值与公式保留 |
| 合并 / 拆分单元格 | 补丁保存时用完整合并区域替换该工作表，只保留合并区域左上角的值 |
| 插入/删除行列、新建工作表 | 受影响的工作表按模型重建；条件格式、数据验证、批注、表格对象等高级内容可能丢失（保存前会确认） |
| 工作表隐藏 / 保护 | 隐藏状态与保护（含密码哈希）写入 xlsx；已保护的工作表在本工具内不可编辑 |
| 图表、透视表、图片、VBA、切片器、外部链接 | ExcelJS 无法保留；打开时警示，保存时默认建议另存副本 |
| `.xls` | 可查看、编辑和原位保存。保存时会按当前内容重建整个工作簿：只保留值、数字格式、合并、列宽、工作表顺序与隐藏状态；字体/填充/边框/对齐/行高、公式与工作表保护无法写回（公式落为计算结果）。覆盖前自动备份；工作簿有保护时需先用 Excel 撤销 |
| CSV / TSV | 按原分隔符、换行风格和 BOM 写回；GBK/GB18030 中文编码保持不变；不支持隐藏与保护 |
| 格式转换（另存为） | 目标扩展名决定格式；xlsx → csv/tsv/xls、xls → csv/tsv 为导出，当前文档不变；xls → xlsx 或 xls → xls、csv/tsv → xlsx、csv ↔ tsv 会切换文档格式。.xls 导出只含值、数字格式、合并和列宽（公式落为计算结果），样式/行高/保护不保留 |
| 排序 / 筛选 | 只影响查看，不写入文件，也不改变行顺序 |

常用公式在应用内计算（复杂函数如 VLOOKUP、数组公式、名称管理器不计算，保留原缓存值，由 Excel 打开时重算）；图表/透视表/条件格式编辑、工作表标签颜色、宏与密码文件、ods、打印/PDF、多窗口（仅单窗口多标签）、协作、云同步、深色模式不做。

## 备份

- 每次覆盖保存前自动复制原文件，每个文件保留最近 10 份。
- 位置：应用数据目录下的 `backups/`（macOS 通常为 `~/Library/Application Support/com.zjf.app.tools.quicksheet/backups/`）。
- 通过「文件 → 历史备份…」查看和恢复；恢复前会再为当前文件做一份安全备份。

## 已知问题

- macOS 安装包未签名。首次打开如提示「无法验证开发者」，请在 Finder 中右键应用选择「打开」，或执行 `xattr -dr com.apple.quarantine /Applications/QuickSheet.app`。
- 首次打开「文稿」「桌面」「下载」等受系统隐私保护的目录中的文件时，macOS 会询问是否允许访问；允许后即可正常打开。
- 文件关联在开发模式（`tauri dev`）下不生效，需安装打包后的应用验证。
- 超大表格（数万行）为保证响应速度会启用分页（每页 500 行），样式可能降级显示；表格数据本身不受影响。

## 作者

- GitHub：[@qq476605474](https://github.com/qq476605474)
- B 站：[space.bilibili.com/29222259](https://space.bilibili.com/29222259)
- 项目主页：<https://github.com/qq476605474/quick-sheet>

用着有问题、或者想要什么功能，欢迎提 issue。

## 许可

MIT