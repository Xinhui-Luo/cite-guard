# cite-guard

**English** | [简体中文](./README.md)

> **Zero-dependency** (Python 3.9+ stdlib) academic citation verifier (anti-hallucination via Crossref / OpenAlex / arXiv), metadata enricher, linter, and journal-aware formatter (GB/T 7714-2015, IEEE, AIAA, Elsevier, Harvard/APA, clean BibTeX, and native Word `.docx` with hanging indent).

## Highlights

- **Anti-hallucination traffic-light audit**: Checks `.bib`, plain text, Markdown (auto-slicing `## References` / `## 参考文献`), JSON, or `.docx` manuscripts (auto-locating reference headings and stopping before Acknowledgements / Appendix / Biography) against Crossref, OpenAlex, and arXiv:
  - 🟢 **`VERIFIED`**: Confirmed match; backfills missing DOI, volume, issue, and page ranges (disable via `--no-enrich`).
  - 🟡 **`MISMATCH`**: Real work found, but year/author/title/DOI conflicts with official metadata; reports exact diffs without silently mutating fields.
  - 🔴 **`HALLUCINATED`**: No matching work or similarity too low; flags in red and returns exit code **`2`** for CI/pre-submission gating.
  - 🟠 **`UNREACHABLE`**: Network outage, timeout, or HTTP 429/5xx error (with automatic retry); never misclassified as `HALLUCINATED` and does not return exit code `2`.
- **GB/T 7714-2015 & top-venue formatting**: Handles `[J]`/`[C]`/`[D]`/`[M]`/`[R]`/`[EB/OL]` document type codes, 3-author truncation (`等` / `et al`), protected corporate authors (e.g. `{NASA}`), LaTeX accent decoding, and styles **`gbt7714` / `ieee` / `aiaa` / `elsevier-num` / `harvard` / `apa` / `bibtex`**.
- **Format & consistency linter**: Catches duplicate DOIs/titles (including short CJK titles and normalized DOI URLs), missing journal-mandated DOIs, and illegal full-width Chinese punctuation in both English and Chinese (GB/T 7714) citations.
- **Journal preset integration**: `--journal ieee-tro`, `--journal aiaa-jgcd`, `--journal automatica`, `--journal hkxb-cn` (plus aliases like `JGCD`, `TRO`, `TAC`, `cn-thesis`) via [journal-presets](https://github.com/Xinhui-Luo/journal-presets).
- **Zero external dependencies**: Pure Python 3.9+ standard library, exporting native `.docx` (Times New Roman + SimSun `宋体` + hanging indent) and clean, LaTeX-escaped `.bib` (`--bib-out`).

## Requirements & Installation

- **Python 3.9+** (standard library only; no `pip install` needed).

### CLI Usage

```bash
git clone https://github.com/Xinhui-Luo/cite-guard.git
cd cite-guard
```

### AI Agent Skill Installation (Antigravity / Mira / Claude Code / Codex)

Clone the repository and symlink (or clone directly) into your AI Agent's skills directory. Placing `journal-presets` alongside it automatically enables all 27 Control/Robotics/Aerospace journal presets:

```bash
git clone https://github.com/Xinhui-Luo/cite-guard.git ~/skills-src/cite-guard
git clone https://github.com/Xinhui-Luo/journal-presets.git ~/skills-src/journal-presets

# Antigravity (Gemini)
ln -s ~/skills-src/cite-guard ~/.gemini/config/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.gemini/config/skills/journal-presets

# Mira / Universal Agent Skills
ln -s ~/skills-src/cite-guard ~/.agents/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.agents/skills/journal-presets

# Claude Code
ln -s ~/skills-src/cite-guard ~/.claude/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.claude/skills/journal-presets

# Codex
ln -s ~/skills-src/cite-guard ~/.codex/skills/cite-guard
ln -s ~/skills-src/journal-presets ~/.codex/skills/journal-presets
```

> **Custom `journal-presets` location**: Set `JOURNAL_PRESETS_DIR=/path/to/journal-presets` if `journal-presets` lives outside sibling or standard Agent skill directories. Standalone fallback presets and common aliases work even without `journal-presets` installed.

## Quick Start

```bash
# 1. Verify + enrich + format for IEEE T-RO
python3 scripts/cite_guard.py --file refs.bib --journal ieee-tro

# 2. Extract References from a full .docx manuscript, verify, and export GB/T 7714 .docx + audit report
python3 scripts/cite_guard.py --file manuscript.docx --journal hkxb-cn --docx refs_gb.docx --report audit.md

# 3. Enforce AIAA JGCD DOI check and export a cleaned, enriched BibTeX file
python3 scripts/cite_guard.py --file refs.bib --journal aiaa-jgcd --bib-out clean.bib

# 4. Show DOIs in formatted output without triggering journal-mandated DOI warnings, and disable auto-enrichment
python3 scripts/cite_guard.py --file refs.bib --style ieee --doi --no-enrich

# 5. Offline lint & format (recommended for CNKI/Wanfang Chinese refs without Crossref/OpenAlex DOIs)
python3 scripts/cite_guard.py --file refs.bib --offline --style gbt7714 --docx refs.docx

# 6. Structured JSON output (--style bibtex --json also includes bib_text)
python3 scripts/cite_guard.py --file refs.bib --style bibtex --json
```

## Research Skill Suite

| Repository | Purpose | Status |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | Literature discovery, attribution-audited deep reading, and Obsidian research vault | ✅ Open Source |
| [eq2word](https://github.com/Xinhui-Luo/eq2word) | Paper equations (screenshots / text / PDF) → native Word OMML | ✅ Open Source |
| [tab2word](https://github.com/Xinhui-Luo/tab2word) | Zero-dependency academic three-line table converter for Word/WPS (`.docx`) | ✅ Open Source |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | Machine-readable formatting presets for 27 Control/Robotics/Aerospace journals | ✅ Open Source |
| **cite-guard** (this repo) | Anti-hallucination citation verifier + GB/T 7714 / journal formatter & Word `.docx` exporter | ✅ Open Source |

## License

[MIT](./LICENSE)
