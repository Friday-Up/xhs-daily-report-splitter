<div align="center">

# 📊 XHS Daily Report Splitter

**广告小红书日报工具 —— 一键拆分全量大日报并批量发送项目日报邮件**

*Excel 驱动 · 透视表联动 · 零依赖 · 开箱即用*

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](./LICENSE)
[![Python](https://img.shields.io/badge/Python-3.9+-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![No Dependencies](https://img.shields.io/badge/Dependencies-None-brightgreen.svg)](#-环境要求)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/Friday-Up/xhs-daily-report-splitter/pulls)
[![GitHub Stars](https://img.shields.io/github/stars/Friday-Up/xhs-daily-report-splitter?style=social)](https://github.com/Friday-Up/xhs-daily-report-splitter)

[功能特性](#-功能特性) • [快速开始](#-快速开始) • [使用方法](#-使用方法) • [项目清单格式](#-项目清单格式) • [常见问题](#-常见问题)

</div>

---

## 📖 简介

小红书广告日报的总数据源通常包含 100+ 个项目，但业务实际只需要其中几十个有效项目的单独日报。手动筛选、复制粘贴既耗时又容易出错。

**XHS Daily Report Splitter** 自动完成这一切：从全量大日报中按项目拆分数据，写入小日报模板，生成可直接交付的单项目 Excel 文件。

> 把"每天半小时的复制粘贴"变成"一条命令搞定"。

---

## ✨ 功能特性

| 特性 | 说明 |
| --- | --- |
| 📋 **Excel 项目清单驱动** | 维护一份有效项目清单，脚本只输出清单中的项目 |
| 🔄 **模板完整保留** | 透视表、公式、样式、图表原样保留，只替换数据源 |
| 📌 **透视表自动适配** | 每份小日报的透视表缓存和筛选器自动精简为仅当前项目，Excel/WPS 均可正常打开 |
| 🔍 **Dry-run 预检** | 正式生成前先检查匹配情况，避免遗漏或错误 |
| 📊 **匹配报告** | 自动输出匹配清单、未匹配项目、重复项目报告 |
| 🛡️ **安全发布** | 全部生成并刷新成功后才替换旧日报，失败时不留下半成品 |
| 🚀 **零依赖** | 纯 Python 标准库实现，无需安装 pandas / openpyxl |
| ⚡ **流式处理** | 逐行扫描 XML，支持百万行级大日报，内存占用小 |
| 📧 **邮件安全发送** | 发送前统一校验附件，并用进程锁阻止并发重复发送 |
| 🖥️ **网页版 UI** | 业务人员无需执行命令，浏览器里点按钮完成拆分和发送 |

---

## 🛠️ 环境要求

- **Python 3.9+**（仅使用标准库，无需 `pip install`）

```bash
python3 --version  # 确认版本 >= 3.9
```

---

## 🚀 快速开始

### 1. 克隆项目

```bash
git clone https://github.com/Friday-Up/xhs-daily-report-splitter.git
cd xhs-daily-report-splitter
```

### 2. 准备文件

将业务 Excel 文件放入 `docs/` 目录：

```text
docs/
├── 大日报.xlsx            # 全量数据，需含四个项目数据 sheet
├── 小日报模板.xlsx        # 小日报模板文件（含透视表和公式）
└── 有效项目清单.xlsx      # 业务维护的项目列表
```

> 📝 `docs/` 目录已被 `.gitignore` 排除，业务数据不会上传到 Git。

### 3. 预检（推荐）

```bash
python3 split_xhs_daily_reports_v6.py \
  --source "docs/大日报.xlsx" \
  --template "docs/小日报模板.xlsx" \
  --output-dir "拆分检查" \
  --project-file "docs/有效项目清单.xlsx" \
  --dry-run
```

### 4. 正式生成

```bash
python3 split_xhs_daily_reports_v6.py \
  --source "docs/大日报.xlsx" \
  --template "docs/小日报模板.xlsx" \
  --output-dir "拆分结果" \
  --project-file "docs/有效项目清单.xlsx"
```

### 5. Excel 刷新

- **Windows 且已安装 Microsoft Excel**：拆分完成后，程序会自动调用 Excel 刷新并保存全部文件，可直接发送。
- **macOS、WPS 或跳过自动刷新时**：打开文件后，点击 **数据 → 全部刷新**。

收件人通过邮件打开附件时，Excel 仍可能显示“受保护的视图”。这是邮件附件的安全策略；由于生成端已经保存了刷新结果，收件人不点击“启用编辑”也能看到当前项目数据。

> ⚠️ **注意**：成功完成拆分和 Excel 刷新后，程序才会替换上一份拆分清单记录的日报。无关 Excel、预检和失败任务不会删除旧日报。

---

## 🌐 网页版 UI（推荐业务人员使用）

如果业务人员不想执行命令，可以直接使用网页版界面操作。

### 安装网页 UI 依赖

```bash
pip install -r requirements-web.txt
```

### 启动网页 UI

- **macOS**：双击 `启动网页.command`
- **Windows**：双击 `启动网页.bat`

启动后会自动打开浏览器，地址为 `http://localhost:8501`。

### 网页界面功能

界面有两个标签页：

1. **拆分日报**
   - 自动扫描 `docs/` 目录下的大日报、模板、项目清单
   - 选择文件后点击「开始拆分」

2. **发送邮件**
   - 点击「同步邮件配置表」根据当天拆分结果生成/更新配置表
   - 在 Excel 中维护收件人/抄送人/是否发送
   - 点击「开始发送」批量发送邮件
   - 支持勾选「dry-run 预检」

### 日常网页操作流程

```
1. 把最新大日报、模板、项目清单放入 docs/
2. 双击启动网页.command / 启动网页.bat
3. 在「拆分日报」页选择文件 → 开始拆分
4. 切换到「发送邮件」页 → 同步邮件配置表
5. 用 Excel 打开 docs/邮件配置表.xlsx，补上新项目收件人
6. 回到网页 → 开始发送（可先 dry-run 预检）
7. 查看发送报告
```

---

## 📖 使用方法

### 5. 自动同步配置表（推荐）

业务人员不需要手动维护「项目名称」「邮件标题」「邮件正文」。拆分脚本每天都会生成 `拆分结果/项目拆分清单.csv`，邮件脚本可以根据它自动同步配置表：

```bash
python3 send_xhs_daily_emails.py --sync-config
```

执行后，`docs/邮件配置表.xlsx` 会被更新为当天拆分出的项目列表，并且：

- 只同步状态为“已生成”且附件存在的项目，未匹配项目不会进入发送配置
- 新增的项目：项目名称、标题、正文自动填好，收件人/抄送人留空
- 已存在的项目：保留你之前填写的收件人、抄送人、是否发送
- 标题/正文已手动修改过的项目：保留你的修改
- 原配置表损坏或无法读取时停止同步，不覆盖原文件

业务人员日常只需要：

1. 拆分日报
2. 运行 `--sync-config` 同步项目
3. 在 Excel 里给新项目补收件人/抄送人，把不发的改成「否」
4. 运行正式发送

### 6. 旧报告自动清理

每次发送完成后，脚本会自动清理 `拆分结果/` 目录下超过 7 天的 `邮件发送报告-*.csv`，避免文件越积越多。

如需调整保留天数：

```bash
python3 send_xhs_daily_emails.py --keep-reports 14
```

### 命令参数

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `--source` | 是 | 大日报 Excel 文件路径 |
| `--template` | 是 | 小日报模板 Excel 文件路径 |
| `--output-dir` | 否 | 输出目录，默认 `拆分结果` |
| `--project-file` | 否 | 有效项目清单文件路径（xlsx / csv / txt） |
| `--project-sheet` | 否 | 项目清单中的 sheet 名称，默认自动检测 |
| `--only-project` | 否 | 只导出指定项目，用于测试 |
| `--dry-run` | 否 | 只扫描不生成文件 |
| `--fail-on-missing` | 否 | 存在未匹配项目时返回非 0 状态码 |

### 常用命令

<details>
<summary><b>只生成单个项目（测试用）</b></summary>

```bash
python3 split_xhs_daily_reports_v6.py \
  --source "docs/大日报.xlsx" \
  --template "docs/小日报模板.xlsx" \
  --output-dir "单项目测试" \
  --only-project "项目名称"
```
</details>

<details>
<summary><b>指定项目清单 sheet</b></summary>

```bash
python3 split_xhs_daily_reports_v6.py \
  --source "docs/大日报.xlsx" \
  --template "docs/小日报模板.xlsx" \
  --output-dir "拆分结果" \
  --project-file "docs/有效项目清单.xlsx" \
  --project-sheet "项目表"
```
</details>

<details>
<summary><b>CI/CD 中发现未匹配项目时中断</b></summary>

```bash
python3 split_xhs_daily_reports_v6.py \
  --source "docs/大日报.xlsx" \
  --template "docs/小日报模板.xlsx" \
  --output-dir "拆分检查" \
  --project-file "docs/有效项目清单.xlsx" \
  --dry-run --fail-on-missing
```
</details>

### 输出文件

```text
拆分结果/
├── 项目A.xlsx              # 单项目小日报
├── 项目B.xlsx
├── 项目拆分清单.csv        # 本次拆分匹配清单
├── 未匹配项目.csv          # 清单中有但大日报中没有的项目（仅在存在时生成）
└── 重复项目.csv            # 清单中重复维护的项目（仅在存在时生成）
```

---

## 📋 项目清单格式

推荐使用 `.xlsx` 维护，sheet 名称默认读取【有效项目清单】。

| 项目名 | 是否有效 | 负责人 | 备注 |
| --- | --- | --- | --- |
| 项目A全称 | 是 | 张三 | 正常输出 |
| 项目B全称 | 是 | 李四 | |
| 已停项目 | 否 | 王五 | 暂停输出 |

- **项目名**（必填）：必须与大日报 D 列【归属项目】完全一致
- **是否有效**（建议填写）：填"否"则不输出，留空或填"是"均视为有效
- 也支持 `.csv`、`.txt` 格式

---

## 🔧 处理逻辑

```
大日报【汇总数据源】 ──→ 按 D 列【归属项目】筛选
大日报【投放规划数据】 ─→ 按 A 列【项目】筛选
大日报【项目进度】 ────→ 按 C 列【项目名称】筛选
大日报【笔记对照】 ────→ 按本项目笔记 ID 筛选
有效项目清单 ─────────→ 交集匹配
                           │
                           ▼
                   每个项目生成一份 Excel
                           │
             清理旧外链、旧透视结果和其他项目缓存
```

拆分文件中的透视表旧结果会被清空，打开 Excel 后会从当前项目的数据源自动刷新；如果未自动刷新，请使用 **数据 → 全部刷新**。

---

## ❓ 常见问题

<details>
<summary><b>打开生成的 Excel 后透视表没有数据？</b></summary>

Windows 生成端安装 Microsoft Excel 时，脚本会在拆分完成后自动刷新并保存。如果日志显示 Excel 自动刷新失败，请勿发送文件，先处理错误后重新拆分。

macOS、WPS 或使用 `--skip-excel-finalize` 时，点击 **数据 → 全部刷新**，或右键透视表选择 **刷新**。

如果 Excel 提示修复并删除了透视表，请确认使用的是最新版脚本（v6 已修复 XML 兼容性问题）。
</details>

<details>
<summary><b>有效项目清单里有项目但没有生成对应文件？</b></summary>

检查输出目录下的 `未匹配项目.csv`。常见原因：项目名不完全一致（注意空格、全半角符号）、当天大日报中该项目无数据、是否有效列填了"否"。
</details>

<details>
<summary><b>需要安装 pandas 或 openpyxl 吗？</b></summary>

不需要。脚本只使用 Python 标准库，直接操作 xlsx 的底层 XML。
</details>

<details>
<summary><b>脚本会修改原始文件吗？</b></summary>

不会。脚本只读取 `docs/` 下的原始文件，所有输出写入独立的输出目录。
</details>

<details>
<summary><b>多次运行会覆盖之前的拆分结果吗？</b></summary>

会，但只在本次全部文件生成成功后替换上一份拆分清单记录的日报。拆分或 Excel 刷新失败时，旧日报保持不变；输出目录中的无关 Excel 不会被删除。
</details>

<details>
<summary><b>模板列结构变了怎么办？</b></summary>

当前脚本要求大日报和模板都包含【汇总数据源】【投放规划数据】【项目进度】【笔记对照】。其中【汇总数据源】仍按 `SOURCE_TO_TARGET` 映射；如果该 sheet 列结构发生变化，需要同步调整映射。
</details>

---

## 📁 项目结构

```text
xhs-daily-report-splitter/
├── README.md
├── split_xhs_daily_reports_v6.py   # 核心拆分脚本
├── send_xhs_daily_emails.py        # 邮件发送脚本
├── launcher.py                     # 交互式启动器
├── app.py                          # 网页版 UI（Streamlit）
├── 启动网页.command                # macOS 双击启动网页 UI
├── 启动网页.bat                    # Windows 双击启动网页 UI
├── requirements-web.txt            # 网页 UI 依赖
├── .env.example                    # 邮箱凭据示例
├── docs/                           # 业务文件目录（.gitignore 排除）
│   └── README.md                   # 文件格式说明
├── 拆分检查/                       # dry-run 输出（.gitignore 排除）
└── 拆分结果/                       # 正式输出（.gitignore 排除）
```

---

## 📧 邮件自动发送

与日报拆分配套，支持按项目自动匹配附件并批量发送邮件。

### 1. 准备配置表

运行以下命令生成示例配置表：

```bash
python3 send_xhs_daily_emails.py --create-sample
```

生成的 `docs/邮件配置表.xlsx` 包含以下字段：

| 字段 | 说明 |
| --- | --- |
| 项目名称 | 与拆分脚本输出的项目名/文件名对应 |
| 收件人邮箱 | 多个邮箱用 `;` 或 `,` 分隔 |
| 抄送人邮箱 | 多个邮箱用 `;` 或 `,` 分隔 |
| 邮件标题 | 支持 `{项目名}`、`{日期}` 变量，留空用默认模板 |
| 邮件正文 | 支持 `{项目名}`、`{日期}` 变量，留空用默认模板 |
| 是否发送 | 填「否」则跳过该行 |

**正文自动附数据表格**：发送时程序会自动读取附件【BY项目】sheet 的透视数据（全部日期行 + 总计，列范围：项目 ~ 综合得分），以蓝头表格追加到正文末尾（HTML 邮件，纯文本正文不受影响）。前提：附件经过 Microsoft Excel 刷新保存（Windows 拆分流程会自动刷新；未经刷新的文件透视缓存是旧数据，程序会自动识别并降级为纯文本发送，日志提示「正文附表：无」）。

### 2. 配置邮箱凭据

推荐方式：将 `.env.example` 复制为 `.env` 并填入真实密码。

```bash
cp .env.example .env
# 编辑 .env，填入 XHS_MAIL_USER 和 XHS_MAIL_PASS
```

支持的环境变量：

| 变量 | 默认值 | 说明 |
| --- | --- | --- |
| `XHS_MAIL_HOST` | `smtp.ssjxgroup.com` | SMTP 服务器 |
| `XHS_MAIL_PORT` | `25` | SMTP 端口 |
| `XHS_MAIL_USER` | - | SMTP 登录账号 |
| `XHS_MAIL_PASS` | - | SMTP 登录密码 |
| `XHS_MAIL_SENDER` | 与 `XHS_MAIL_USER` 相同 | 发件人邮箱 |

### 3. 预检（dry-run）

先不实际发送，检查附件匹配和邮件内容：

```bash
python3 send_xhs_daily_emails.py --dry-run
```

### 4. 正式发送

```bash
python3 send_xhs_daily_emails.py
```

或使用启动器：

```bash
python3 launcher.py
# 选择 2. 发送邮件
```

### 5. 自动同步配置表（推荐）

业务人员不需要手动维护「项目名称」「邮件标题」「邮件正文」。拆分脚本每天都会生成 `拆分结果/项目拆分清单.csv`，邮件脚本可以根据它自动同步配置表：

```bash
python3 send_xhs_daily_emails.py --sync-config
```

执行后，`docs/邮件配置表.xlsx` 会被更新为当天拆分出的项目列表，并且：

- 只同步状态为“已生成”且附件存在的项目，未匹配项目不会进入发送配置
- 新增的项目：项目名称、标题、正文自动填好，收件人/抄送人留空
- 已存在的项目：保留你之前填写的收件人、抄送人、是否发送
- 标题/正文已手动修改过的项目：保留你的修改
- 原配置表损坏或无法读取时停止同步，不覆盖原文件

业务人员日常只需要：

1. 拆分日报
2. 运行 `--sync-config` 同步项目
3. 在 Excel 里给新项目补收件人/抄送人，把不发的改成「否」
4. 运行正式发送

### 6. 旧报告自动清理

每次发送完成后，脚本会自动清理 `拆分结果/` 目录下超过 7 天的 `邮件发送报告-*.csv`，避免文件越积越多。

如需调整保留天数：

```bash
python3 send_xhs_daily_emails.py --keep-reports 14
```

### 命令参数

| 参数 | 说明 |
| --- | --- |
| `--config` | 配置表路径，默认 `docs/邮件配置表.xlsx` |
| `--output-dir` | 拆分结果目录，默认 `拆分结果` |
| `--host` / `--port` | SMTP 服务器和端口 |
| `--user` / `--password` | SMTP 账号和密码 |
| `--sender` | 发件人邮箱 |
| `--no-tls` | 禁用 STARTTLS |
| `--delay` | 每封邮件间隔秒数，默认 1 |
| `--date` | 指定日期 `YYYY/MM/DD`，默认今天 |
| `--dry-run` | 只预检不发送 |
| `--create-sample` | 生成示例配置表 |
| `--sync-config` | 根据拆分结果同步邮件配置表 |
| `--keep-reports` | 保留邮件发送报告天数，默认 7 |

### 自动定时发送（后期）

验证 1-2 周稳定后，可用系统定时任务每天自动触发：

- **Windows**：任务计划程序运行 `python send_xhs_daily_emails.py`
- **macOS**：`launchd` 配置每日定时运行
- **Linux**：`cron` 配置

> ⚠️ **注意**：京东企业邮箱有每日发件上限（约 300 封），当前项目规模（20-60 封/天）在安全范围内。脚本默认每封邮件间隔 1 秒，可降低风控概率。

## 📅 日常操作流程

```
1. 下载最新大日报 → 放入 docs/
2. 确认 docs/有效项目清单.xlsx 是否需要更新
3. 执行拆分 dry-run 预检
4. 查看未匹配项目和重复项目报告
5. 确认无误后执行正式拆分
6. 打开输出文件抽查 → 数据刷新
7. 运行邮件发送（dry-run 验证后正式发送）
8. 查看邮件发送报告
9. 交付业务
```

---

## 🤝 Contributing

欢迎提交 Issue 和 Pull Request。

---

## 📄 License

[MIT](./LICENSE)
</div>
