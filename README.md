<div align="center">

# 🧹 桌面清理助手 · Desktop Cleanup Assistant

**找出一个月以上没打开过的桌面文件，勾选确认后一键清理。**
**Find desktop files you have not opened in over a month, review them, and clean them up safely.**

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-blue)](https://learn.microsoft.com/powershell/)
[![Windows](https://img.shields.io/badge/Windows-10%20%7C%2011-lightgrey)](https://www.microsoft.com/windows)
[![License](https://img.shields.io/badge/license-MIT-green)](LICENSE)
[![No Console](https://img.shields.io/badge/console-window-none-brightgreen)](#为什么不会弹出黑色窗口--why-no-black-console-window)

[中文](#中文) · [English](#english)

</div>

---

<a name="中文"></a>

## 中文

### ✨ 特性

| | |
|---|---|
| 🕵️ **智能判定** | 按「最后访问 / 最后修改时间」判定陈旧文件，并自动识别资源管理器批量刷新造成的假时间戳 |
| 🗂️ **分组展示** | 「建议删除」（临时件 / 日志 / 缓存 / 空文件）与「可能误删」（文档 / 安装包 / 素材）分开展示 |
| 🛡️ **默认保守** | 「可能误删」分组**默认不勾选**，不会误伤你的重要文件 |
| ♻️ **可还原** | 默认走**回收站**，误删了还能还原；只有你主动勾选「彻底删除」才会永久删除 |
| 🚀 **不卡死** | 扫描在后台进程中进行，界面全程可响应，随时可取消 |
| 🪟 **无黑窗** | 用 VBS 以图形方式启动，全程**不会出现黑色控制台窗口** |
| 🎨 **自带图标** | 同一枚 logo 贯穿：桌面快捷方式、窗口标题栏、**任务栏按钮**、**界面左上角标题区**，弹窗标题栏也一致 |
| 📄 **操作留痕** | 每次清理都会在桌面根目录生成一份日志，记录删除方式与文件清单 |
| 🧲 **自动补齐** | 删除完成后自动把桌面剩余图标按原网格排紧，补齐被删文件留下的空位（底栏勾选，默认开启） |
| 🧩 **图标整理** | 工具栏「整理图标」：按类型归类分区，或按 7 种固定图案（网格 / 环形 / 心形 / 星形 / 菱形 / 对角线 / 分栏）排列，实时预览，可一键撤销上次整理 |

### 📸 界面预览

| 主界面 | 删除确认 |
|---|---|
| ![主界面](screenshots/main-window.png) | ![删除确认](screenshots/confirm-dialog.png) |
| **图标整理 · 按类型归类分区** | **图标整理 · 按图案排列** |
| ![图标整理](screenshots/arrange-dialog.png) | ![按图案排列](screenshots/arrange-pattern.png) |

<p align="center">
  <img src="screenshots/icon.png" width="96" alt="应用图标" />
  <sub>应用图标</sub>
</p>

### 🖥️ 运行要求

- Windows 10 / 11
- Windows PowerShell 5.1 或更高（系统自带，无需安装）
- 无需管理员权限

### 🚀 安装

#### 方式一：一键安装（推荐）

把仓库克隆或下载到本地，然后：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

安装完成后，桌面上会出现一个带图标的 **`桌面清理助手`** 快捷方式，双击即可使用。
其余文件（`.ps1` / `.vbs` / `.ico`）会自动隐藏，桌面上保持整洁。

> 想查看被隐藏的文件？安装时加 `-ShowFiles` 参数即可保持它们可见：
> ```powershell
> powershell -ExecutionPolicy Bypass -File .\install.ps1 -ShowFiles
> ```

#### 方式二：手动安装

1. 把 `src\DesktopCleanup.ps1` 复制到桌面，改名为 `桌面清理助手.ps1`
2. 把 `src\DesktopCleanup.ico` 复制到桌面
3. 新建一个 `双击运行.vbs` 文件，内容见 [`docs/launcher.vbs`](docs/launcher.vbs)（**注意保存为 GBK 编码**）
4. 右键桌面 → 新建快捷方式 → 目标填 `C:\Windows\System32\wscript.exe` →
   参数填 `"你的桌面路径\双击运行.vbs"` → 起始位置填桌面路径
5. 快捷方式「更改图标」选 `桌面清理助手.ico`

#### 方式三：直接跑脚本（开发者）

```powershell
powershell -ExecutionPolicy Bypass -STA -File .\src\DesktopCleanup.ps1
```

### 🧩 使用方法

1. 双击桌面上的 **`桌面清理助手`**
2. 等待扫描完成（状态栏实时显示已检查文件数与耗时，30GB 约 1 分钟）
3. 在列表里勾选想清理的文件
   - 「建议删除」默认已勾选
   - 「可能误删」默认**未勾选**，需要你手动确认
4. 想连回收站都不经过？勾选顶部「彻底删除」——主按钮会变成红色的 **「永久删除所选文件」**
5. 底栏的「删除后自动排列图标补齐缺口」默认已勾选：清理完成后，桌面剩余图标会按原来的行列自动排紧，
   填掉被删文件留下的空位；不想让图标移动就取消勾选
6. 想整理桌面图标时，点工具栏右侧的 **「整理图标」**：
   - **按类型归类分区**：文件夹 / 快捷方式 / 文档表格 / 图片音视频 / 压缩包程序 / 其他 各自成块，类别与类别之间空一列
   - **按图案排列**：网格、环形、心形、星形、菱形、对角线、分栏，共 7 种固定图案
   - 弹窗里会实时预览最终效果；点「应用排列」生效，不满意可点「撤销上次整理」还原（仅本次运行期间有效）
7. 点击主按钮，确认弹窗后完成清理

### 🔍 判定规则：什么算「一个月没打开过」

| 项目 | 规则 |
|---|---|
| 默认阈值 | **30 天**（可在脚本参数中调整 `-Days`） |
| 时间基准 | 默认取「最后访问时间」与「最后修改时间」的**较晚者** |
| 反假时间戳 | 若同一分钟内被访问的文件 **≥ 5 个**，判定为「资源管理器批量刷新图标」，此时**忽略访问时间**，改用最后修改时间 |
| 扫描范围 | 当前用户桌面根目录；勾选「包含子文件夹」后递归扫描 |
| 扫描对象 | 普通文件；**自动跳过快捷方式（`.lnk`）、目录、以及各类系统/隐藏配置文件** |
| 列表上限 | 最多列出 **2000 条**候选（防止几十万项把界面撑爆），状态栏会提示是否被截断 |

被判定为「建议删除」的典型文件：

- 临时文件：`*.tmp`、`*.temp`、`~$*`（Office 锁文件）、`*.bak`
- 日志与缓存：`*.log`、`*.dmp`、`*.cache`、各类 `.cache`/缓存目录产物
- 空文件：大小为 0 字节的文件

被判定为「可能误删」的典型文件：文档、表格、图片、压缩包、安装程序（`.exe` / `.msi`）等。

### ⚠️ 安全提示

- **默认删除走回收站**，误删可以右键回收站还原。
- 只有勾选「彻底删除」才会**永久删除，不可恢复**；确认弹窗会红色警告。
- 清理前会检查文件是否被占用，被占用的文件会自动跳过并记入日志。
- 每次清理都会在**桌面根目录**生成一份 `桌面清理助手-清理日志-*.txt`，记录每个文件的方式、时间与结果。
- 「删除后自动排列图标补齐缺口」只调整**桌面图标的位置**，不会改动任何文件内容，也不会增删图标；取消勾选后桌面保持原样。
- 「整理图标」同样只调整**桌面图标的位置**，不改动任何文件内容，也不会增删图标；「撤销上次整理」只保存在本次程序运行期间，关闭程序后不再保留。
- 本工具**只扫描当前用户自己的桌面**，不会碰其它用户目录与系统目录。

### ❓ 故障排查

| 现象 | 处理办法 |
|---|---|
| 双击快捷方式没反应 | 确认 `C:\Windows\System32\wscript.exe` 存在；按住 Shift 右键快捷方式 → 打开文件所在位置，检查隐藏文件是否还在 |
| 脚本中文乱码 / 报错 | 脚本必须是 **UTF-8 with BOM** 编码；用记事本「另存为 → UTF-8」保存不带 BOM 会乱码 |
| 提示「禁止运行脚本」 | 以管理员身份打开 PowerShell 执行 `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` |
| 弹出黑色窗口 | 说明用的不是 VBS 启动器，请按上面的「手动安装」重建 `双击运行.vbs` |
| 扫描很慢 | 首次扫描会读取整个桌面的文件元数据，属正常现象；可先不勾选「包含子文件夹」 |
| 找不到图标 | 桌面上的 `.ico` 文件必须与脚本在**同一目录**，脚本按 `*.ico` 自动匹配 |

### 🗑️ 卸载

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Uninstall
```

卸载只移除快捷方式与脚本，**不会动你的任何桌面文件**。

### 📁 仓库结构

```
desktop-cleanup-assistant/
├── install.ps1                 # 一键安装 / 卸载脚本
├── src/
│   ├── DesktopCleanup.ps1      # 主程序（WinForms 界面 + 扫描 + 清理）
│   └── DesktopCleanup.ico      # 应用图标（7 档尺寸）
├── docs/
│   ├── launcher.vbs            # 无黑窗启动器模板（GBK 编码）
│   └── rules.md                # 判定规则与算法细节
├── screenshots/
│   ├── main-window.png
│   ├── confirm-dialog.png
│   ├── arrange-dialog.png
│   ├── arrange-pattern.png
│   └── icon.png
├── LICENSE
└── README.md
```

### 📜 许可证

[MIT](LICENSE)

---

<a name="english"></a>

## English

### ✨ Features

| | |
|---|---|
| 🕵️ **Smart detection** | Uses last-access / last-modified time, and automatically ignores the bogus timestamps caused by Explorer bulk-refreshing icons |
| 🗂️ **Grouped view** | "Recommended to delete" (temp / logs / cache / empty files) and "May be a mistake" (documents / installers / assets) are listed separately |
| 🛡️ **Safe by default** | The "May be a mistake" group is **unchecked by default** |
| ♻️ **Reversible** | Deletion goes to the **Recycle Bin** by default; permanent deletion only happens when you explicitly opt in |
| 🚀 **Non-blocking** | Scanning runs in a background process — the UI stays responsive and can be cancelled |
| 🪟 **No console window** | Launched through a VBS stub, so **no black console window ever appears** |
| 🎨 **Branded icon** | One logo everywhere: desktop shortcut, window title bar, **taskbar button**, **the app header**, and dialog title bars |
| 📄 **Audit log** | Every cleanup writes a log file to the desktop root |
| 🧲 **Automatic gap filling** | After a cleanup, remaining desktop icons are re-packed into the existing grid so deleted files leave no holes (footer option, on by default) |
| 🧩 **Icon organizer** | Toolbar button "整理图标": group icons into category blocks, or arrange them into 7 fixed patterns (grid / ring / heart / star / diamond / diagonal / columns), with live preview and one-step undo of the last arrangement |

### 📸 Screenshots

| Main window | Confirmation dialog |
|---|---|
| ![Main window](screenshots/main-window.png) | ![Confirmation](screenshots/confirm-dialog.png) |
| **Icon organizer · grouped by type** | **Icon organizer · fixed pattern** |
| ![Icon organizer](screenshots/arrange-dialog.png) | ![Pattern layout](screenshots/arrange-pattern.png) |

### 🖥️ Requirements

- Windows 10 / 11
- Windows PowerShell 5.1+ (built in, nothing to install)
- No administrator rights required

### 🚀 Installation

```powershell
git clone https://github.com/<your-account>/desktop-cleanup-assistant.git
cd desktop-cleanup-assistant
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

You end up with a single **`桌面清理助手`** shortcut on your desktop. Add `-ShowFiles` to keep the
supporting files visible, or `-Uninstall` to remove everything again (your own files are never touched).

### 🔍 How "not opened in over a month" is decided

- Default threshold: **30 days** (configurable via `-Days`)
- Baseline: the later of last-access time and last-modified time
- Anti-bogus rule: when **5 or more** files share the same access minute, that is treated as an Explorer
  bulk icon refresh — access time is ignored and the modified time is used instead
- Scope: the current user's desktop root; optionally recurse into subfolders
- Skipped: shortcuts (`.lnk`), directories, and hidden/system files
- The list is capped at **2000 entries** so a huge desktop can never freeze the UI

### ⚠️ Safety

- Deletion uses the **Recycle Bin** by default, so mistakes are recoverable.
- Ticking **"彻底删除" (permanent delete)** turns the main button red and makes deletion irreversible;
  the confirmation dialog warns accordingly.
- Files that are in use are skipped automatically and recorded in the log.
- A `桌面清理助手-清理日志-*.txt` report is written to the desktop root after every cleanup.
- "删除后自动排列图标补齐缺口" (auto-arrange to fill gaps) only moves **desktop icon positions** — it never
  touches file contents and never adds or removes icons. Untick it to leave the layout untouched.
- "整理图标" (Icon organizer) likewise only moves **desktop icon positions** — it never touches file contents
  and never adds or removes icons. "撤销上次整理" (undo) is kept in memory for the current run only.
- Only the current user's own desktop is ever scanned.

### ❓ Troubleshooting

| Symptom | Fix |
|---|---|
| Shortcut does nothing | Make sure `C:\Windows\System32\wscript.exe` exists and the hidden `.vbs` file is still next to the script |
| Garbled Chinese / parse errors | The script must be saved as **UTF-8 with BOM** for PowerShell 5.1 |
| "Scripts are disabled" error | Run `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` in an elevated PowerShell |
| A black window flashes | You are not using the VBS launcher — recreate `双击运行.vbs` as described in the Chinese section |
| Icon is missing | The `.ico` file must sit in the same folder as the script; the script auto-detects `*.ico` |

### 📁 Repository layout

```
desktop-cleanup-assistant/
├── install.ps1                 # one-click installer / uninstaller
├── src/
│   ├── DesktopCleanup.ps1      # main program (WinForms UI, scanner, cleaner)
│   └── DesktopCleanup.ico      # application icon (7 sizes)
├── docs/
│   ├── launcher.vbs            # console-free launcher template (GBK)
│   └── rules.md                # detection rules in detail
├── screenshots/
├── LICENSE
└── README.md
```

### 📜 License

[MIT](LICENSE)
