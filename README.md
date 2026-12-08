# Personal Monthly Ledger & Bank Reconciliation Statement

A lightweight, 100% local-first personal bookkeeping web application with automatic month-to-month balance carry-forward and bank-style Monthly Reconciliation Statement (`.xlsx`) export.

[中文说明](#-个人月度收支对账账本)

---

## Key Features

- **100% Local Storage**: Powered by a local Python HTTP server + SQLite (`data/ledger.db`) using integer-cent arithmetic (`INTEGER`) to avoid floating-point rounding errors. Also works standalone by opening `记账入口.html` directly (via browser `LocalStorage`) and auto-syncs when the local server is running.
- **Monthly Reconciliation & Auto Carry-Forward**:
  - `Closing Balance = Opening Balance + Total Income - Total Expense`
  - Each month's closing balance automatically becomes the next month's opening balance.
  - Supports overriding any month's opening balance manually or resetting it to inherit from the previous month.
- **Sticky Quick-Entry Panel**: Fixed left-hand entry widget with 4 fields (**Type**, **Date**, **Amount**, **Purpose**) supporting Enter-to-submit rapid logging and auto-suggested historical purposes.
- **Real-Time Running Balance**: Transaction table calculates running balance after every single entry, with type filtering, purpose search, inline editing, and two-click delete confirmation.
- **Bank-Style Excel Export (`.xlsx`)**: One-click export generates a formatted Chinese Monthly Reconciliation Statement with an executive summary box, transaction ledger with live Excel formulas (`=G9-E10+F10`, `=SUM(...)`), and a purpose breakdown summary table.

## Requirements

- **Python**: 3.10+ (tested on Python 3.13)
- **Dependencies**: `xlsxwriter>=3.1.0` (see `requirements.txt`)
- **OS**: Windows (one-click `.bat` / `launch.py`), or macOS/Linux via `python -m app.server`

## Quick Start

1. **Clone the repository & install dependencies**:
   ```bash
   git clone <your-repo-url>
   cd <repo-folder>
   pip install -r requirements.txt
   ```
2. **Launch the app**:
   - **Windows**: Double-click `启动记账本.bat` (or run `python launch.py`). It starts the local server in the background (`127.0.0.1:8765`) and opens your browser automatically.
   - **macOS / Linux / Manual**:
     ```bash
     python -m app.server --open-browser
     ```
3. **Run automated tests**:
   ```bash
   python -m unittest discover -s tests -v
   ```

## Project Structure

```text
├── 记账入口.html              # Web UI entry point
├── 启动记账本.bat             # Windows one-click launcher
├── launch.py                  # Background server launcher & port-conflict handler
├── requirements.txt           # Python dependencies
├── app/
│   ├── database.py            # SQLite connection & schema initialization
│   ├── ledger_service.py      # Monthly balance carry-forward & transaction logic
│   ├── excel_exporter.py      # xlsxwriter Monthly Reconciliation Statement generator
│   └── server.py              # Local ThreadingHTTPServer REST API & static file server
├── static/
│   ├── style.css              # Two-column bank statement dashboard styles
│   ├── app.js                 # Frontend state, offline fallback & client-side .xlsx export
│   ├── favicon.ico            # Multi-resolution app icon
│   └── favicon.svg            # Vector app icon
└── tests/
    └── test_ledger_and_excel.py  # Unit & HTTP integration tests
```

## Privacy Note

All personal financial data (`data/ledger.db`), exported Excel statements (`报表/*.xlsx`), JSON backups, and Windows `.lnk` shortcuts are excluded by `.gitignore` so your personal records are never committed to Git.

---

# 个人月度收支对账账本

一款轻量级、**100% 本地存储**的个人手动记账网页工具，支持跨月期初/期末余额自动结转，并可按月一键生成银行对账单风格的中文 Excel（`.xlsx`）月度收支对账报表。

## 核心功能

- **纯本地数据存储**：后端采用 Python + SQLite（`data/ledger.db`）本地存储，底层以整数“分”进行精确运算，彻底杜绝浮点数精度误差；同时支持直接双击 `记账入口.html` 离线记账（浏览器本地存储），连接本地服务时自动使用本地数据库。
- **跨月余额自动联动**：
  - `月末余额 = 月初余额 + 本月总收入 - 本月总支出`
  - 当月月末余额自动结转为下个月的月初余额；
  - 支持随时手动修改任意月份的月初余额，也可一键恢复自动继承上月月末余额。
- **常驻快速记账小窗口**：左侧固定录入面板，仅需填写**收支类型、日期、金额、用途**四项，支持回车连续录入，并自动记忆历史常用用途供快速点选。
- **实时余额流水与筛选**：右侧流水表逐笔计算交易后实时余额，支持按收支类型过滤、用途关键词搜索、单笔编辑及防误删二次确认。
- **银行式月度 Excel 对账单**：一键导出 `.xlsx` 报表并自动归档至 `报表/` 目录，内含顶部对账摘要框、带 Excel 实时结余公式（`=G9-E10+F10`、`=SUM(...)`）的逐笔流水表，以及底部按“用途”分类汇总占比表。

## 环境要求

- **Python**：3.10 及以上（已在 Python 3.13 验证）
- **依赖库**：`xlsxwriter>=3.1.0`（见 `requirements.txt`）

## 快速开始

1. **安装依赖**：
   ```bash
   pip install -r requirements.txt
   ```
2. **启动记账本**：
   - **Windows 用户**：直接双击 `启动记账本.bat`（或运行 `python launch.py`），将自动在后台启动本地服务（`127.0.0.1:8765`）并打开浏览器。
   - **命令行 / 其他系统**：
     ```bash
     python -m app.server --open-browser
     ```
3. **运行自动化测试**：
   ```bash
   python -m unittest discover -s tests -v
   ```

## 隐私与开源安全说明

仓库已配置 `.gitignore`，默认自动忽略本地数据库（`data/`、`*.db*`）、导出的 Excel 报表（`报表/`、`*.xlsx`）、手动备份（`*备份*.json`）、Windows 快捷方式（`*.lnk`）及 `__pycache__/`，确保你日常记账产生的任何个人隐私数据都不会被提交到 GitHub。
