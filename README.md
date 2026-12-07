# cite-guard

[English](./README_EN.md) | **简体中文**

> **零外部依赖**（Python 3.9+ 标准库）的参考文献**防幻觉验真 + 自动补全元数据 + GB/T 7714 / 期刊格式一键排版**工具与 AI Skill，原生联动 [journal-presets](https://github.com/Xinhui-Luo/journal-presets) 27 个控制/机器人/航空航天期刊规范。

---

## 解决什么痛点？

1. **抓出 AI 编造的假文献（红黄绿灯审计）**：输入 `.bib`、文本/Markdown 甚至直接丢整篇 `.docx` 论文（自动定位「参考文献 / References」章节并在「致谢 / Appendix / 作者简介」前截断），实时对接 **Crossref + OpenAlex + arXiv** 逐条核验：
   - 🟢 **`VERIFIED`**：真文献，自动补全缺失的 DOI、卷（vol）、期（no）、页码（pp）（可用 `--no-enrich` 关闭）；
   - 🟡 **`MISMATCH`**：真有这篇论文，但**年份/作者/标题/DOI 被 AI 改错了**，精确列出差异且绝不静默覆盖；
   - 🔴 **`HALLUCINATED`**：查无此文或相似度极低，直接标红拦截并返回退出码 **`2`**（适合接入 CI / 交稿前门禁）；
   - 🟠 **`UNREACHABLE`**：断网、超时或 API 429/5xx 限流导致无法完成核验（已自动重试），**不误判为幻觉，不触发退出码 `2`**。
2. **一键搞定国标 GB/T 7714-2015 & 顶刊格式**：
   - 自动处理 `[J]`/`[C]`/`[D]`/`[M]`/`[R]`/`[EB/OL]` 文献类型标识、超 3 位作者截断加 `等` / `et al`、保护机构作者（如 `{NASA}`）、解码 LaTeX 重音符号、检查中英文文献中的非法全角标点与重复 DOI/标题；
   - 支持 **`gbt7714` / `ieee` / `aiaa` / `elsevier-num` / `harvard` / `apa` / `bibtex`**；
   - 原生支持 `--journal ieee-tro` / `--journal aiaa-jgcd` / `--journal automatica` / `--journal hkxb-cn`（及 `JGCD` / `TRO` / `航空学报` / `cn-thesis` 等别名）自动匹配目标期刊引用风格与 DOI 必填要求。
3. **零依赖直出原生 Word `.docx` 与干净 `.bib`**：纯 Python 3.9+ 标准库生成，自带 **Times New Roman + 宋体** 与标准**悬挂缩进（Hanging Indent）**，打开就能直接粘进学位论文或投稿稿件；配合 `--bib-out` 可同步导出转义规范、补全后的干净 `.bib`。

---

## 环境要求与安装

- **运行环境**：Python **3.9+**（零第三方依赖，无需 `pip install`）。

### 方式一：命令行直接使用

```bash
git clone https://github.com/Xinhui-Luo/cite-guard.git
cd cite-guard
```

### 方式二：安装为 AI Agent Skill（Antigravity / Mira / Claude Code / Codex）

将仓库克隆到本地后，软链接（或直接克隆）到对应 Agent 的 Skills 目录即可自动触发（推荐把 `journal-presets` 也放到同一 Skills 目录以启用全部 27 个期刊规范）：

```bash
# 示例：克隆到统一目录后建立软链接
git clone https://github.com/Xinhui-Luo/cite-guard.git ~/skills-src/cite-guard
git clone https://github.com/Xinhui-Luo/journal-presets.git ~/skills-src/journal-presets

# Antigravity (Gemini)
ln -s ~/skills-src/cite-guard ~/.gemini/config/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.gemini/config/skills/journal-presets

# Mira / 通用 Agent Skills 目录
ln -s ~/skills-src/cite-guard ~/.agents/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.agents/skills/journal-presets

# Claude Code
ln -s ~/skills-src/cite-guard ~/.claude/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.claude/skills/journal-presets

# Codex
ln -s ~/skills-src/cite-guard ~/.codex/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.codex/skills/journal-presets
```

> **自定义 `journal-presets` 路径**：若 `journal-presets` 不在同级目录或常见 Agent Skills 目录下，可通过环境变量 `JOURNAL_PRESETS_DIR=/path/to/journal-presets` 指定；未安装时也会自动回退到内置常用期刊与别名表。

---

## 快速上手

```bash
# 1. 验真 + 补全卷期页码 + 按 IEEE T-RO 格式输出
python3 scripts/cite_guard.py --file refs.bib --journal ieee-tro

# 2. 直接读取整篇 Word 论文的「参考文献」章节，验真并按 GB/T 7714 导出新 .docx + 审计报告
python3 scripts/cite_guard.py --file 论文初稿.docx --journal hkxb-cn --docx 参考文献_国标版.docx --report audit.md

# 3. 按 AIAA JGCD 要求强制检查 DOI，并导出清洗补全后的干净 .bib
python3 scripts/cite_guard.py --file refs.bib --journal aiaa-jgcd --bib-out clean.bib

# 4. 在输出中显示 DOI 但不触发期刊必填告警，且不自动补全缺失字段
python3 scripts/cite_guard.py --file refs.bib --style ieee --doi --no-enrich

# 5. 离线模式（适合知网 CNKI / 万方中文文献：仅做重复/全角标点/缺字段体检与国标排版，不联网）
python3 scripts/cite_guard.py --file refs.txt --offline --style gbt7714 --docx refs.docx

# 6. 结构化 JSON 输出（--style bibtex --json 会额外包含 bib_text 字段）
python3 scripts/cite_guard.py --file refs.bib --style bibtex --json
```

> **提示（中文知网/万方文献）**：大量国内学位论文与部分中文期刊未注册国际 Crossref/OpenAlex DOI，建议先用 `--offline --style gbt7714` 完成排版与格式体检，再对英文文献及带 DOI/arXiv 的条目执行在线验真。

---

## 科研 Skill 矩阵（Research Skill Suite）

| 项目 | 定位 | 状态 |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | 科研前半程：文献检索验真、归因精读、逆向降维开题、Obsidian 知识库 | ✅ 已开源 |
| [eq2word](https://github.com/Xinhui-Luo/eq2word) | 论文公式截图/文本/整篇 PDF → Word 原生可编辑 OMML 公式 | ✅ 已开源 |
| [tab2word](https://github.com/Xinhui-Luo/tab2word) | 论文表格截图/LaTeX/CSV → Word 原生标准学术三线表（零依赖） | ✅ 已开源 |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | 控制·机器人·航空航天 27 个中英文期刊机器可读排版规范底座 | ✅ 已开源 |
| **cite-guard**（本仓库） | 参考文献防幻觉验真 + 元数据补全 + GB/T 7714 / 期刊格式 & Word `.docx` 导出 | ✅ 已开源 |

## License

[MIT](./LICENSE)
