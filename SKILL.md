---
name: cite-guard
description: >-
  Verify academic references against Crossref, OpenAlex, and arXiv to catch AI-hallucinated
  citations and metadata mismatches, enrich missing DOI/volume/issue/pages, lint formatting
  issues (duplicates, Chinese full-width punctuation in English and Chinese refs), and export
  publication-ready GB/T 7714-2015, IEEE, AIAA, Elsevier, Harvard/APA, clean BibTeX, or native
  Word .docx (with hanging indent) — zero external dependencies and native --journal preset
  integration. Use when the user asks to check, verify, de-hallucinate, clean, or format paper
  references.
---

# cite-guard：参考文献防幻觉验真 + 期刊国标一键排版

面向论文写作与交稿前核查的**零依赖参考文献审计与格式化 Skill**（Python 3.9+ 标准库）：支持输入 `.bib` / `.txt` / `.md` / `.docx`（自动定位「参考文献 / References」章节并在「致谢 / Appendix / 作者简介」前停止）或 JSON，实时对接 **Crossref + OpenAlex + arXiv** 逐条验真，输出**红黄绿灯审计报告**，自动补全缺失的 DOI/卷/期/页码，并一键导出符合 **GB/T 7714-2015 / IEEE / AIAA / Elsevier / Harvard / APA** 的干净 `.bib` 或带悬挂缩进的原生 Word `.docx`。

## 红黄绿灯审计纪律（反幻觉硬护栏）

- 🟢 **`VERIFIED`**：DOI / arXiv（含 `10.48550/arXiv.*`）精确命中，或标题高相似度且年份/第一作者一致；仅在此状态下按需自动补全缺失卷期页码与 DOI（除非传入 `--no-enrich`）。
- 🟡 **`MISMATCH`**：命中真实论文，但输入的**年份、作者、标题或 DOI/arXiv ID 存在冲突**（典型 AI 半真半假拼凑幻觉），逐条列出 `diffs`，**绝不静默覆盖或补全字段**，须提示用户核对。
- 🔴 **`HALLUCINATED`**：Crossref / OpenAlex / arXiv 均查无此文或最高相似度过低（`< 0.62`），标红拦截（脚本返回退出码 `2`），**严禁把未核实文献直接塞进终稿**。
- 🟠 **`UNREACHABLE`**：请求遭遇断网、超时、HTTP 429 限流或 5xx 服务端异常（已自动重试）导致无法完成核验；**不会误判为 `HALLUCINATED`，也不会触发退出码 `2`**，需提示用户稍后复检或改用离线排版。
- ⚪ **`UNCHECKED`**：`--offline` 离线模式，仅执行去重/缺字段/全角标点体检与格式排版。

## 退出码语义（Exit Codes）

- `0`：正常完成且**无 `HALLUCINATED` 红灯条目**（即使存在 `MISMATCH`、`UNREACHABLE` 或格式 `lint_warnings` 仍返回 `0`，请在报告/JSON 中核查具体告警）。
- `1`：命令行参数错误、空输入/交互式 TTY 未提供 `--file`、文件不存在、损坏的 `.docx`/JSON 或未知 `--journal` 预设名。
- `2`：检出至少 1 条 🔴 **`HALLUCINATED`** 疑似幻觉文献（可用于 CI / 交稿前质量门禁）。

## 常用执行命令与参数（Python 3.9+ 标准库，零外部依赖）

```bash
# 1. 核验 .bib / 文本 / Word 参考文献，按国标 GB/T 7714-2015 输出并导出 Word .docx + 审计报告
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --style gbt7714 --docx refs_gb.docx --report audit.md

# 2. 直接联动 journal-presets 期刊规范（如 IEEE T-RO / AIAA JGCD / Automatica / 航空学报）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file paper.docx --journal hkxb-cn --docx hkxb_refs.docx
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --journal aiaa-jgcd --bib-out clean.bib

# 3. 验真但不自动改写缺失字段，并在输出中显式附上 DOI（不触发期刊必填 DOI 告警）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --no-enrich --style ieee --doi

# 4. 仅做离线格式检查与排版（不联网）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.txt --offline --style ieee --docx ieee_refs.docx

# 5. 结构化 JSON 输出（--style bibtex --json 会额外返回 bib_text 字段）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --style bibtex --json
```

### 核心选项说明

- `--style {gbt7714,ieee,aiaa,elsevier-num,harvard,apa,bibtex}`：指定输出引用风格（优先级高于 `--journal` 默认风格）。
- `--journal <id|alias>`：按 `journal-presets` 自动设置目标期刊引用风格与 DOI 必填规则（如 `ieee-tro`、`JGCD`、`automatica`、`航空学报`、`cn-thesis`）。
- `--doi`：在格式化结果中显示 DOI；**仅控制输出展示，不触发「缺失必填 DOI」告警**（仅当 `--journal` 声明 `doi_required: true` 时才会对缺 DOI 条目发出 lint 警告）。
- `--no-enrich`：关闭 `VERIFIED` 条目的元数据自动补全，仅输出验真结论与差异。
- `--offline`：跳过在线 API 验真，仅运行离线 lint（重复 DOI/标题、缺失字段、中英文非法全角标点）与排版导出。
- `--docx <path>` / `--bib-out <path>` / `--report <path>` / `--json`：分别导出原生 Word（悬挂缩进）、清洗后 BibTeX、Markdown 审计报告或完整 JSON。

### `journal-presets` 发现路径与 `JOURNAL_PRESETS_DIR`

使用 `--journal` 时按以下优先级自动定位 `journal-presets` 仓库，无需手动修改代码：
1. 环境变量 `JOURNAL_PRESETS_DIR`（显式指定目录路径，优先级最高）；
2. 未解引用的软链接同级目录（如 `~/.agents/skills/journal-presets`）；
3. 仓库同级/子目录（`../journal-presets`、`./journal-presets`）；
4. 常见 AI Agent Skill 目录（`~/.agents/skills/`、`~/.mirasim/skills/`、`~/.claude/skills/`、`~/.gemini/config/skills/`、`~/.codex/skills/`、`~/journal-presets`）；
5. 若未安装 `journal-presets`，自动回退至内置常用期刊及别名表（`JGCD`/`TRO`/`TAC`/`HKXB`/`航空学报`/`自动化学报`/`thesis`/`cn-thesis` 等）。

### 中文文献（知网 CNKI / 万方）离线工作流提示

国内学位论文及部分中文期刊（知网 CNKI / 万方 / 维普）往往未在 Crossref 或 OpenAlex 注册 DOI，直接联网核验可能返回无匹配（误报 `HALLUCINATED`）。处理包含大量中文文献的列表时建议：
1. 对知网/万方导出的 `.bib` 或题录文本，先使用 `--offline --style gbt7714`（或 `--journal hkxb-cn` / `--journal cn-thesis`）完成 **GB/T 7714-2015 排版、重复检测与全角标点体检**；
2. 对英文文献及带 DOI/arXiv ID 的中文核心期刊文献执行在线验真；对未注册国际 DOI 的中文条目人工对照知网/万方原题录确认，切勿盲信无结果判定。

### JSON 输入格式（Schema）

支持通过 `--file refs.json` 或 `stdin` 传入以下任一结构（亦支持直接回灌 `--json` 输出做二次处理）：
- **字符串数组**：`["[1] J. Smith, \"Title,\" IEEE TAC, 2023.", ...]`
- **对象数组** 或 **`{"references": [...]}`**：每条对象支持以下可选字段：
  ```json
  {
    "index": 1,
    "citekey": "kalman1960new",
    "entry_type": "article",
    "title": "A New Approach to Linear Filtering and Prediction Problems",
    "authors": ["Rudolf Emil Kalman"],
    "venue": "Journal of Basic Engineering",
    "year": "1960",
    "volume": "82",
    "issue": "1",
    "pages": "35-45",
    "publisher": "",
    "doi": "10.1115/1.3662552",
    "arxiv_id": "",
    "url": ""
  }
  ```

## 交付要求

向用户汇报时始终包含：
1. **核验统计摘要**（🟢 已验证 / 🟡 字段冲突 / 🔴 疑似幻觉 / 🟠 网络不可达 / ⚪ 离线未核验 条数）；
2. **所有红灯/黄灯/橙灯条目清单与具体冲突字段、lint 告警**；
3. **生成的 `.docx` / `.bib` / `audit.md` 路径**（若用户要求落盘）。
