# 【整合版】EM自动化脚本 v1.0

> Grafana All Ticket 自动下载 + KPM 号自动提交/导出 — 单浏览器双标签页架构

## 功能概览

| 模块 | 功能 | 执行时间 |
|------|------|----------|
| **Grafana** | All Ticket 数据自动下载（CSV → XLSX） | 09:00 / 12:00 / 16:00 |
| **Grafana** | PBI 文件数据追加同步 | 16:00（或测试模式） |
| **KPM 功能一** | 进入 KPM 系统，提交 KPM 号 | 程序启动时立即执行 |
| **KPM 功能二** | ABC Bugs List 导出（CSV → XLSX） | 04:00 / 13:00 / 16:00 |
| **KPM 功能三** | Slave Tickets 导出 | 16:00 |
| **监控线程** | Windows Security 智能卡弹窗自动关闭 | 程序启动 15 分钟后 |

## 环境要求

- **Python**: 3.10+
- **浏览器**: Microsoft Edge（用于远程调试模式）
- **操作系统**: Windows 10/11

## 快速开始

### 1. 安装依赖

```bash
pip install -r requirements.txt
```

### 2. 安装 Playwright 浏览器

```bash
playwright install chromium
```

### 3. 启动脚本

```bash
python EM_AUTO.py
```

### 或直接运行 edge.bat 后再启动脚本（手动调试模式）

```bash
edge.bat
python EM_AUTO.py
```

## 打包为 EXE（无需 Python 环境即可运行）

> 使用 `build_exe.bat` 一键将脚本打包为可执行文件，方便分发或在没有 Python 的机器上使用。

### 打包步骤

1. **双击 `build_exe.bat`**（自动安装 PyInstaller 并执行打包）

2. **等待 1-3 分钟**，完成后输出目录：

```
dist\EM_Automated_Scripts\
├── EM_Automated_Scripts.exe    ← 主程序（双击运行）
├── _internal\                  ← 依赖库（不可删除）
├── 启动EM自动化脚本.bat         ← 启动快捷方式
├── edge.bat                    ← Edge 调试工具
├── requirements.txt
├── README.md
└── 打包为ZIP.bat               ← 一键生成压缩包用于分发
```

### 分发给他人使用

- 方式一：直接复制整个 `dist\EM_Automated_Scripts\` 文件夹
- 方式二：双击「打包为ZIP.bat」生成压缩包发送

**接收者只需**：双击 `启动EM自动化脚本.bat` 即可运行，无需安装 Python 或任何依赖库。

> **注意**：目标机器需预装 Microsoft Edge 浏览器。首次运行 EXE 时会自动启动 Edge 调试模式。

## 项目结构

```
EM_Automated_Scripts/
├── EM_AUTO.py              # 主程序（整合版）
├── build_exe.bat           # EXE 打包工具（双击即用）
├── edge.bat                # Edge 调试模式启动脚本（备用）
├── requirements.txt        # Python 依赖库
├── README.md               # 本文件
├── dist/                   # 打包输出目录（build_exe.bat 生成）
│   └── EM_Automated_Scripts/
│       ├── EM_Automated_Scripts.exe  ← 可执行文件
│       ├── _internal/                 ← 运行时依赖
│       └── 启动EM自动化脚本.bat       ← 启动入口
├── error_logs/             # 运行时自动生成 - 错误日志 & 截图
│   ├── error_log.txt       #   KPM 错误日志
│   └── error_logs_screenshot/ # 全屏错误截图
└── run_stability_logs/     # 运行时自动生成 - 任务执行状态记录
    └── run_status_log.txt  #   成功/失败记录 + 页面截图
```

## 工作原理

### 架构设计

```
┌─────────────────────────────────────────────┐
│           EM_AUTO.py 主进程                  │
│                                             │
│  ┌──────────────┐    ┌───────────────────┐  │
│  │ Grafana 标签页 │    │ KPM 标签页         │  │
│  │ (grafana_page)│    │ (kpm_page)        │  │
│  │              │    │                   │  │
│  │ • CSV下载     │    │ • KPM号提交       │  │
│  │ • XLSX转换    │    │ • ABC Bugs导出   │  │
│  │ • PBI同步     │    │ • Slave导出      │  │
│  └──────────────┘    └───────────────────┘  │
│           ↕ 统一 Edge CDP (端口 9222)        │
└─────────────────────────────────────────────┘
```

### 核心流程

1. **启动阶段**
   - 关闭已有 Edge 进程，以调试模式重启（`--remote-debugging-port=9222`）
   - Playwright 通过 CDP 连接 Edge
   - 创建双标签页：Grafana 专用 + KPM 专用

2. **初始化阶段**
   - 初始化 Grafana 页面（打开 Dashboard URL）
   - 执行 KPM 功能一（进入系统、提交 KPM 号）

3. **主循环阶段**（每分钟检查一次）
   - `schedule.run_pending()` → 触发 Grafana 定时下载
   - `auto_handle_session_expiry()` → KPM 会话过期检测
   - 时间判断 → 触发 KPM 定时导出（04:00/13:00/16:00）

4. **后台监控**
   - 智能卡弹窗检测线程（15分钟后启动，每3秒扫描）

## 关键配置项

### Grafana 相关（EM_AUTO.py 第 155-171 行）

```python
DOWNLOAD_DIR = r"...\Grafana_Download\download_files"  # 下载目录
PBI_FILE = r"...\PATEO PBI\WS 4.10 afternoon.xlsx"    # PBI 目标文件
TEST_PBI_MODE = True  # True=每次都同步PBI, False=仅16点同步
```

### KPM 相关（EM_AUTO.py 第 646-649 行）

```python
KPM_DOWNLOAD_DIR = r"...\09_Error Management\CSV"      # KPM 下载目录
SAVE_DIR = r"...\Desktop\KPM_DOWNLOAD\Screenshots"     # 截图保存目录
```

## 日志与错误处理

所有日志和错误截图统一保存在脚本所在目录下：

| 日志类型 | 路径 | 内容 |
|----------|------|------|
| Grafana 错误 | `./error_logs/error_YYYYMMDD_HHMMSS.txt` | 完整 Traceback |
| KPM 运行状态 | `./run_stability_logs/run_status_log.txt` | 成功/失败记录 |
| KPM 错误日志 | `./error_logs/error_log.txt` | 失败原因+时间戳 |
| 页面截图 | `./error_logs/*.png` / `./run_stability_logs/*.png` | 当前页面快照 |
| 全屏截图 | `./error_logs/error_logs_screenshot/*.png` | 整屏捕获 |

## 常见问题

### Q: 启动时报错 `WinError 87: The parameter is incorrect`
**A**: Edge 路径不匹配。确认 `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe` 存在。若安装路径不同，修改第 71 行。

### Q: 报错 `connect ECONNREFUSED ::1:9222`
**A**: Edge 未以调试模式启动成功。先手动运行 `edge.bat` 确认可用，或检查是否有其他 Edge 端口占用。

### Q: 报错 `greenlet.error: Cannot switch to a different thread`
**A**: Playwright 不支持多线程操作同一 page 对象。已修复：session 过期检测改为在主循环内执行。

### Q: 首次登录时智能卡弹窗被误关
**A**: 已设置 15 分钟延迟启动智能卡弹窗监控，避免干扰首次登录流程。

### Q: 如何停止程序？
**A**: 按 `Ctrl+C` 即可安全退出，会自动清理 Playwright 资源。

## 版本历史

| 版本 | 日期 | 说明 |
|------|------|------|
| v1.0 | 2026-05-21 | 整合版发布：grafana_auto_download2.0 + kpm_auto_download3.1 + edge.bat 三合一 |

## 原始来源

- `grafana_auto_download2.0.py` — Grafana All Ticket 数据自动下载工具 v2.0
- `kpm_auto_download3.1.py` — KPM 自动下载工具 v3.1
- `edge.bat` — Edge 浏览器调试模式启动脚本
