# DialogFolderSync

轻量常驻的 Windows 文件对话框目录跟随工具，只保留 Listary 最实用的那一项功能：**任意软件弹出「打开 / 另存为 / 选择文件」对话框时，自动把对话框定位到最近打开的文件所在目录或资源管理器当前浏览目录**。

- 单个 exe，7.25 MB，无 Python 运行时依赖，不需要管理员权限
- 双击即自动安装到 `%LOCALAPPDATA%\DialogFolderSync\` 并注册开机自启
- 约 30 MB 内存，不注入钩子、不劫持搜索、不占剪贴板
- 完整源码开放，Python 3.9 + pywin32，零第三方 GUI 框架

## 下载与安装

直接下载 [DialogFolderSync.exe](DialogFolderSync.exe) 并双击一次：

1. 自动复制自身到 `%LOCALAPPDATA%\DialogFolderSync\`；
2. 自动写入当前用户开机自启项 `HKCU\Software\Microsoft\Windows\CurrentVersion\Run\DialogFolderSync`；
3. 立即启动常驻，之后每次开机自动运行。

亦可打开 [下载页](index.html) 查看图形化说明。

## 工作原理

1. **目标目录跟踪**（每 `poll_ms` 毫秒）
   - 解析 Windows 最近打开的文件：`%APPDATA%\Microsoft\Windows\Recent\*.lnk`，通过 `Shell.Application` 取原始文件路径，取其所在目录；
   - 当资源管理器窗口处于前台时，通过 `Shell.Application.Windows()` 读取其当前浏览目录；
   - `source = auto` 时两个来源都监控，取更新者。
2. **对话框识别**：前台窗口类名 `#32770` 且标题匹配中英文文件对话框关键字（打开 / 另存为 / 选择文件 / 选择文件夹 / 导入 / 浏览 / Open / Save As… 等），也可以通过 `extra_title_patterns` 扩展正则。
3. **自动定位**：主方案直接向对话框的「文件名」编辑框（控件 ID `1148`）写入目标目录并回车 —— 标准公共对话框识别目录路径后会进入该目录且**保持打开**，不误触发打开文件。若用户已输入内容，定位后会恢复原输入。无 `1148` 控件时回退到 `Ctrl+L` 地址栏输入（`KEYEVENTF_UNICODE`，支持中文路径，不碰剪贴板）。跨进程写控件使用 `SendMessageTimeout(800ms)`，避免对方进程无响应时挂死。
4. **切回同步**：前台窗口变化时重新触发检测，对应 Listary「切换一下文件再切回对话框」的体验。

## 托盘菜单

| 操作 | 效果 |
|---|---|
| 左键单击 | 立即同步当前对话框 |
| 暂停 / 继续 | 临时关闭 / 开启自动同步 |
| 立即同步当前对话框 | 手动触发一次 |
| 打开配置文件 | 打开 `%LOCALAPPDATA%\DialogFolderSync\config.json` |
| 重新加载配置 | 不重启进程生效 |
| 开启 / 关闭开机自启 | 增删 HKCU Run 项 |
| 卸载 | 取消自启并删除安装目录 |
| 退出 | 结束常驻 |

托盘悬浮提示显示当前目标目录名（或「尚无目标目录」）。

## 配置

打包版运行时配置文件：`%LOCALAPPDATA%\DialogFolderSync\config.json`；源码开发时读取脚本同目录下的 `config.json`。

```json
{
  "enabled": true,
  "poll_ms": 300,
  "min_interval_ms": 800,
  "sync_on_focus": true,
  "dialog_settle_ms": 700,
  "source": "auto",
  "nav_method": "filename",
  "debug_log": false,
  "extra_title_patterns": []
}
```

| 字段 | 说明 |
|---|---|
| `enabled` | 自动同步总开关 |
| `poll_ms` | 前台轮询间隔（毫秒） |
| `min_interval_ms` | 两次导航的最小间隔，防止连续弹窗抖动 |
| `sync_on_focus` | 对话框获得前台时是否自动同步 |
| `dialog_settle_ms` | 识别到对话框后的等待时间，给控件初始化留余量 |
| `source` | `auto` / `explorer` / `recent` |
| `nav_method` | `filename`（推荐，无需焦点）/ `address`（Ctrl+L） |
| `debug_log` | 开启后写入 `%LOCALAPPDATA%\DialogFolderSync\debug.log` |
| `extra_title_patterns` | 追加的对话框标题正则表达式列表 |

## 源码与重新构建

源码为单文件 [dialog_folder_sync.py](dialog_folder_sync.py)，打包配置见 [DialogFolderSync.spec](DialogFolderSync.spec)。

依赖：Windows 10/11 64 位、Python 3.9 + `pywin32`、`PyInstaller`。

```bash
python -m pip install pywin32 pyinstaller

python -m PyInstaller --onefile --noconsole --clean \
  --name DialogFolderSync \
  --distpath dist --workpath build --specpath . \
  dialog_folder_sync.py
```

调试运行（带日志）：

```bash
python dialog_folder_sync.py --debug
```

## 适用范围与边界

- 支持标准 Windows 公共文件对话框（`#32770`：打开 / 另存为 / 选择文件 / 选择文件夹 / 导入 / 浏览等，中英文标题）。
- 不支持 Qt / WPF 等自绘的文件选择弹窗。
- 若某软件打开文件不写 Windows Recent，则由资源管理器当前浏览目录提供目标。
- 仅作用于当前 Windows 用户（HKCU Run），无需管理员权限。

## 版本

- **v1.0.0**（2026-12-23）：首个可分发版本，单文件 exe + 自安装 + 开机自启 + 托盘管理。
