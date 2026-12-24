# source-data-audit

A cross-agent **Research Source Data (`.xlsx`) Integrity & Statistical Consistency Audit** skill implementing a non-interactive, lossless **CP0–CP9** workflow.

Built with a portable local Python OOXML engine (`zipfile` + `lxml` only — no `openpyxl` required), it preserves every original value, formula, number format, chart, and embedded TIFF/PNG image **byte-for-byte**, highlights flagged cells by risk tier, inserts horizontal right-side explanation tables, creates a master `Data Integrity Review Report` worksheet, prefixes `Severe`/`High` tabs with `⚠️`, runs an automated **CP9 byte-exact integrity check**, and writes `<name>_Audited.xlsx` into an `audited/` subfolder next to the source file(s).

> **中文简介**：面向科研论文 Source Data（`.xlsx`）的跨 Agent 数据完整性与统计一致性核查 Skill（CP0–CP9 全自动无损流程）。采用本地 Python OOXML 引擎（仅依赖标准库 + `lxml`），在**不修改原始文件、字节级保留所有原始数值/公式/格式/内嵌图片**的前提下，完成全表与跨文件异常筛查、风险分级高亮、右侧横向说明表、`Data Integrity Review Report` 汇总页、`⚠️` 工作表标记及 CP9 无损校验，并将结果输出到原文件同级 `audited/` 子目录中。

---

## Disclaimer / 免责声明

> This tool is intended **only for research data quality control and anomaly-pattern detection**. All outputs represent **data-anomaly risks or verification clues** requiring manual inspection against raw instrument exports and laboratory records, and **cannot independently establish research misconduct**. Legitimate technical explanations may include measurement precision, rounding, formula-based calculations, instrument export formats, small sample sizes, normalization procedures, or shared reference cohorts.
>
> 本工具仅用于科研数据质量控制与异常模式筛查，所有发现均属于需要结合原始仪器导出文件与实验记录复核的数据异常风险或核查线索，不能单独构成学术不端结论。

---

## Key Capabilities / 核心能力

- **Single-File & Folder Batch Mode**：支持单个 `.xlsx` 文件或整个文件夹批量核查（自动执行跨文件精确重复、5 位小数尾数及大整数 `mod 1000` 对比）。
- **Token-Saving Local Engine**：`scripts/audit_scan.py` 在本地完成数值解析与多维模式扫描，仅向 Agent 输出紧凑摘要，避免大表格撑爆上下文额度。
- **Lossless OOXML Annotation (`CP7–CP9`)**：`scripts/audit_annotate.py` 直接操作 OOXML 节点，不重编码图片/图表，不改动原始单元格值、公式、`numFmtId`、`sharedStrings.xml` 与列宽，并内置 CP9 逐格字节校验。
- **CP0–CP9 Structured Audit**：
  - **CP0–CP1**：工作表结构测绘、保护基线、原始测量值/公式/统计汇总/编号列分类
  - **CP2**：精确重复（表内/跨表/跨文件）、3 列横向向量重复、前导数字改写/长尾有效数字后缀匹配（`≥6` 位）、小数位异常、去零末位数字卡方检验、两位小数递增/递减/叠字键盘连敲检验、行级精度跳变
  - **CP3**：残留逻辑/随机/硬编码偏移/直引公式核查（`RAND`/`IF`/`=B3+10`/`=B3` 等）、固定加减/乘除偏移、等差数列、固定比例模板、高精反推均值、整数偏移小数尾数、`0.1` 整数倍小数尾数偏移（支持高精度 `n=3` 复孔）、单表及跨表大整数 `mod 1000` 偏移、长队列列内固定行偏移（`offset +k`）块重复与步长平移、偶数行前半段 vs 后半段翻倍/镜像队列检测、纵向逐日单调排序
  - **CP4**：共享公式展开、`#REF!`/`#DIV/0!`、缓存值不一致、`AVERAGE(...)` 静默漏格、无公式硬编码 `Mean/SD/SEM` 自动反验（含漏算第 1 复孔检测）、领域公式及跨表共享队列行对齐与表底孤立单元格检查
  - **CP5–CP6**：生物学与实验逻辑核查、强制误报过滤（含双分层并集多重集自动豁免、小分母有理数过滤、生日悖论随机碰撞阈值与大组学表过滤）、四级风险定级（`Severe` / `High` / `Medium` / `Low`）
  - **CP7–CP9**：四色高亮、右侧横向说明表、总览报告页、`⚠️` 标签（严格遵守 Excel UTF-16 ≤ 31 字符限制）与 CP9 无损验证门禁

---

## Requirements / 环境依赖

- **Python 3.9+**
- **`lxml`** (`pip install -r requirements.txt`)

```bash
pip install -r requirements.txt
```

---

## Installation / 安装（跨 Agent 通用）

### Option 1: Skills CLI (Recommended)

```bash
npx skills add tu-p-le-ma/source-data-audit
```

### Option 2: Clone & Auto-Link Local Agents (macOS / Linux)

```bash
git clone https://github.com/tu-p-le-ma/source-data-audit.git
cd source-data-audit
./install.sh
```

`install.sh` installs the canonical copy into `~/.agents/skills/source-data-audit` and automatically creates symlinks for any installed agents detected on your machine:

| Agent | Skill Path |
| --- | --- |
| Cross-Agent Standard / OpenCode | `~/.agents/skills/source-data-audit` |
| Claude Code | `~/.claude/skills/source-data-audit` |
| Codex CLI | `~/.codex/skills/source-data-audit` |
| Gemini CLI | `~/.gemini/skills/source-data-audit` |
| Antigravity | `~/.gemini/config/skills/source-data-audit` |
| DeepSeek Harness (DSH) | `~/.dsh/skills/source-data-audit` |
| Tencent WorkBuddy / CodeBuddy | `~/.workbuddy/skills/source-data-audit` / `~/.codebuddy/skills/source-data-audit` |
| Cursor | `~/.cursor/skills/source-data-audit` |

Start a new session in your agent after installation so it reloads the skill registry.

---

## Usage / 使用方法

### 1. In Any AI Agent / 在 Agent 对话中调用

Provide a local `.xlsx` file path or a folder containing Source Data workbooks:

- `Audit /path/to/Source_Data.xlsx using source-data-audit`
- `请使用 source-data-audit 核查 /path/to/paper_folder 中的全部表格`

The agent will automatically run CP0–CP9 and save validated outputs into `/path/to/audited/<name>_Audited.xlsx` without touching the original files.

### 2. Standalone CLI & Synthetic Demo / 命令行与合成演示

Run the included **purely synthetic** demo (no real publication data included) to verify your environment end-to-end:

```bash
# 1. Generate synthetic demo workbook (examples/demo_source_data.xlsx)
python3 -B examples/generate_demo.py

# 2. Run CP0-CP5 scanner
python3 -B scripts/audit_scan.py examples/demo_source_data.xlsx --out examples/demo_out/scan

# 3. Run CP7-CP9 lossless annotator + CP9 validator
python3 -B scripts/audit_annotate.py examples/demo_source_data.xlsx examples/demo_findings.json --out-dir examples/demo_out/audited
```

Expected final line:
```text
CP9 PASS: examples/demo_out/audited/demo_source_data_Audited.xlsx | ... original cells byte-exact | ... highlighted | ⚠️ tabs=2
```

---

## Repository Layout / 目录结构

```text
source-data-audit/
├── SKILL.md                   # Cross-agent skill specification (CP0–CP9)
├── README.md                  # Documentation (EN / ZH)
├── LICENSE                    # MIT License
├── requirements.txt           # Python dependency (lxml)
├── install.sh                 # Auto-installer & multi-agent symlinker
├── .gitignore
├── scripts/
│   ├── audit_scan.py          # CP0–CP5 local OOXML scanner (single & batch)
│   └── audit_annotate.py      # CP7–CP9 lossless OOXML annotator & CP9 validator
└── examples/
    ├── generate_demo.py       # Synthetic demo workbook generator (no real paper data)
    └── demo_findings.json     # Sample CP6 findings JSON for demo_source_data.xlsx
```

---

## License

[MIT License](LICENSE)
