<div align="center">

# 📊 XHS Daily Report Splitter

**小红书广告日报批量拆分工具 —— 一键将全量大日报拆分为单项目小日报**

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
| 🚀 **零依赖** | 纯 Python 标准库实现，无需安装 pandas / openpyxl |
| ⚡ **流式处理** | 逐行扫描 XML，支持百万行级大日报，内存占用小 |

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
├── 大日报.xlsx            # 第三方平台导出的全量数据（含【汇总数据源】sheet）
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

### 5. 打开 Excel 刷新

生成的文件打开后，点击 **数据 → 全部刷新** 即可看到完整的透视表和公式结果。

> ⚠️ **注意**：`拆分结果` 目录下的文件会被覆盖。如需保留历史版本，请先备份或更换 `--output-dir`。

---

## 📖 使用方法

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
                            │
有效项目清单 ───────────→ 交集匹配
                            │
                            ▼
                    每个项目生成一份 Excel
                            │
                    ┌───────┴───────┐
                    ▼               ▼
            替换【汇总数据源】   更新透视表缓存
              sheet 数据       精简为仅当前项目
```

---

## ❓ 常见问题

<details>
<summary><b>打开生成的 Excel 后透视表没有数据？</b></summary>

点击 **数据 → 全部刷新**，或右键透视表选择 **刷新**。脚本已设置打开时自动刷新，但部分 Excel 版本可能不生效。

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

会。`--output-dir` 指定的目录下，同名项目文件会被覆盖。如需保留历史版本，请先备份该目录或更换输出目录名。
</details>

<details>
<summary><b>模板列结构变了怎么办？</b></summary>

当前脚本要求大日报和小日报模板的【汇总数据源】列结构一致（A-AO，共 41 列，1:1 对应）。如果列结构发生变化，需要修改脚本中的 `SOURCE_TO_TARGET` 映射。
</details>

---

## 📁 项目结构

```text
xhs-daily-report-splitter/
├── README.md
├── split_xhs_daily_reports_v6.py   # 核心脚本
├── docs/                           # 业务文件目录（.gitignore 排除）
│   └── README.md                   # 文件格式说明
├── 拆分检查/                       # dry-run 输出（.gitignore 排除）
└── 拆分结果/                       # 正式输出（.gitignore 排除）
```

---

## 📅 日常操作流程

```
1. 下载最新大日报 → 放入 docs/
2. 确认 docs/有效项目清单.xlsx 是否需要更新
3. 执行 dry-run 预检
4. 查看未匹配项目和重复项目报告
5. 确认无误后执行正式生成
6. 打开输出文件抽查 → 数据刷新
7. 交付业务
```

---

## 🤝 Contributing

欢迎提交 Issue 和 Pull Request。

---

## 📄 License

[MIT](./LICENSE)
</div>
