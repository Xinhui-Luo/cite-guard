# cite-guard

[English](./README_EN.md) | **简体中文**

> **零外部依赖**的参考文献**防幻觉验真 + 自动补全元数据 + GB/T 7714 / 期刊格式一键排版**工具与 AI Skill，原生联动 [journal-presets](https://github.com/Xinhui-Luo/journal-presets) 27 个控制/机器人/航空航天期刊规范。

---

## 解决什么痛点？

1. **抓出 AI 编造的假文献（红黄绿灯审计）**：输入 `.bib`、文本列表甚至直接丢整篇 `.docx` 论文，实时对接 **Crossref + OpenAlex + arXiv** 逐条核验：
   - 🟢 **`VERIFIED`**：真文献，自动补全缺失的 DOI、卷（vol）、期（no）、页码（pp）；
   - 🟡 **`MISMATCH`**：真有这篇论文，但**年份/作者/标题被 AI 改错了**，精确列出差异；
   - 🔴 **`HALLUCINATED`**：查无此文或相似度极低，直接标红拦截（返回非零退出码 `2`）。
2. **一键搞定国标 GB/T 7714-2015 & 顶刊格式**：
   - 自动处理 `[J]`/`[C]`/`[D]`/`[M]`/`[EB/OL]` 文献类型标识、超 3 位作者截断加 `等` / `et al`、检查英文文献误混中文全角标点、重复 DOI/标题去重；
   - 支持 **`gbt7714` / `ieee` / `aiaa` / `elsevier-num` / `harvard` / `apa` / `bibtex`**；
   - 原生支持 `--journal ieee-tro` / `--journal aiaa-jgcd` / `--journal automatica` / `--journal hkxb-cn` 自动匹配目标期刊引用风格与 DOI 必填要求。
3. **零依赖直出原生 Word `.docx`**：纯 Python 3 标准库生成，自带 **Times New Roman + 宋体** 与标准**悬挂缩进（Hanging Indent）**，打开就能直接粘进学位论文或投稿稿件。

---

## 快速上手

```bash
git clone https://github.com/Xinhui-Luo/cite-guard.git
cd cite-guard

# 1. 验真 + 补全卷期页码 + 按 IEEE T-RO 格式输出
python3 scripts/cite_guard.py --file refs.bib --journal ieee-tro

# 2. 直接读取整篇 Word 论文的「参考文献」章节，验真并按 GB/T 7714 导出新 .docx + 审计报告
python3 scripts/cite_guard.py --file 论文初稿.docx --journal hkxb-cn --docx 参考文献_国标版.docx --report audit.md

# 3. 按 AIAA JGCD 要求强制检查 DOI，并导出清洗补全后的干净 .bib
python3 scripts/cite_guard.py --file refs.bib --journal aiaa-jgcd --bib-out clean.bib

# 4. 离线模式（仅做重复/标点/缺字段体检与排版，不联网）
python3 scripts/cite_guard.py --file refs.txt --offline --style gbt7714 --docx refs.docx
```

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
