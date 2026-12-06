---
name: cite-guard
description: >-
  Verify academic references against Crossref, OpenAlex, and arXiv to catch AI-hallucinated
  citations and metadata mismatches, enrich missing DOI/volume/issue/pages, lint formatting
  issues (duplicates, Chinese full-width punctuation in English refs), and export publication-ready
  GB/T 7714-2015, IEEE, AIAA, Elsevier, Harvard/APA, clean BibTeX, or native Word .docx
  (with hanging indent) — zero external dependencies and native --journal preset integration.
  Use when the user asks to check, verify, de-hallucinate, clean, or format paper references.
---

# cite-guard：参考文献防幻觉验真 + 期刊国标一键排版

面向论文写作与交稿前核查的**零依赖参考文献审计与格式化 Skill**：支持输入 `.bib` / `.txt` / `.md` / `.docx`（自动定位「参考文献 / References」章节）或 JSON，实时对接 **Crossref + OpenAlex + arXiv** 逐条验真，输出**红黄绿灯审计报告**，自动补全缺失的 DOI/卷/期/页码，并一键导出符合 **GB/T 7714-2015 / IEEE / AIAA / Elsevier / Harvard / APA** 的干净 `.bib` 或带悬挂缩进的原生 Word `.docx`。

## 红黄绿灯审计纪律（反幻觉硬护栏）

- 🟢 **`VERIFIED`**：DOI / arXiv 精确命中，或标题高相似度且年份/第一作者一致；自动补全缺失卷期页码与 DOI。
- 🟡 **`MISMATCH`**：命中真实论文，但输入的**年份、作者或标题存在冲突**（典型 AI 半真半假拼凑幻觉），逐条列出 `diffs`，绝不静默覆盖，须提示用户核对。
- 🔴 **`HALLUCINATED`**：Crossref / OpenAlex / arXiv 均查无此文或最高相似度过低（`< 0.62`），标红拦截（脚本返回退出码 `2`），**严禁把未核实文献直接塞进终稿**。

## 常用执行命令（纯 Python 3 标准库，零外部依赖）

```bash
# 1. 核验 .bib 或纯文本/Word 参考文献，按国标 GB/T 7714-2015 输出并导出 Word .docx
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --style gbt7714 --docx refs_gb.docx --report audit.md

# 2. 直接联动 journal-presets 期刊规范（如 IEEE T-RO / AIAA JGCD / Automatica / 航空学报）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file paper.docx --journal hkxb-cn --docx hkxb_refs.docx
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --journal aiaa-jgcd --bib-out clean.bib

# 3. 仅做离线格式检查与排版（不联网）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.txt --offline --style ieee --docx ieee_refs.docx

# 4. 结构化 JSON 输出（便于 Agent 进一步二次处理）
python3 "<SKILL_DIR>/scripts/cite_guard.py" --file refs.bib --json
```

## 交付要求

向用户汇报时始终包含：
1. **核验统计摘要**（🟢 已验证 / 🟡 字段冲突 / 🔴 疑似幻觉 条数）；
2. **所有红灯/黄灯条目清单与具体冲突字段**；
3. **生成的 `.docx` / `.bib` / `audit.md` 路径**（若用户要求落盘）。
