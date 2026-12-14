# Changelog

All notable changes to `cite-guard` will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.1.2] - 2026-12-14

### Improved
- **GPT-6.3 Astra & OpenAI Codex Skill Compatibility (`SKILL.md`, `agents/openai.yaml`, `tests/test_cite_guard.py`)**:
  - Tightened `SKILL.md` frontmatter `description` (559 → 245 chars) with front-loaded triggers to prevent skill-index truncation in Codex;
  - Added official `agents/openai.yaml` metadata (`interface` + `policy.allow_implicit_invocation: true`) and explicit autonomous execution / user-override rules to avoid unnecessary approval pauses;
  - Added `test_skill_metadata_and_openai_yaml` regression guard in `tests/test_cite_guard.py`.

## [1.1.1] - 2026-12-07

### Fixed
- **Python 3.9–3.11 compatibility (`scripts/cite_guard.py`)**: Extracted regex substitution out of an f-string expression in `_lookup_arxiv()` to avoid `SyntaxError: f-string expression part cannot include a backslash` on Python 3.9–3.11.
- **Windows CI smoke check (`.github/workflows/ci.yml`)**: Switched the CLI smoke check step to `shell: python` for reliable cross-platform execution on Windows PowerShell.

## [1.1.0] - 2026-12-07

### Added
- **Cross-skill `journal-presets` discovery**: Searches `JOURNAL_PRESETS_DIR`, un-resolved symlink sibling directories, resolved sibling/child directories, and common AI Agent skill folders (`~/.agents/skills`, `~/.mirasim/skills`, `~/.claude/skills`, `~/.gemini/config/skills`, `~/.codex/skills`, `~/journal-presets`).
- **Dynamic preset loader**: Loads `resolve_preset.py` via `importlib.util.spec_from_file_location` without polluting `sys.modules`, checks canonical `citation.style` first, and expands standalone built-in journal alias resolution (`JGCD`, `TRO`, `TAC`, `HKXB`, `航空学报`, `自动化学报`, `thesis`, `cn-thesis`, etc.).
- **BibTeX enhancements**: Supports corporate/protected `{...}` authors without splitting on inner `and` or scrambling initials, decodes common LaTeX accents and symbol escapes (`{\"u}`, `{\'e}`, `{\c{c}}`, `\&`, `~`, `\%`, etc.), skips `@comment{...}` with balanced braces and `%` line comments, supports `institution` / `howpublished` / `editor`, and escapes `%`, `&`, `_`, `#`, `$` while preserving `publisher`, `url`, `eprint`/`archivePrefix`, `school`/`institution`, `--` page ranges, and `_parse_author_name`-derived citekeys in `format_bibtex_list`.
- **Plain-text, Markdown & `.docx` extraction**: Matches numbered/spaced reference headings (`7. 参考文献`, `5 References`, `参 考 文 献`, `References:`, `Bibliography`), stops at trailing sections (`致谢`, `Acknowledgements`, `Appendix`, `附录`, `作者简介`, `Biography`), restricts heading-less `.docx` extraction to numbered references, slices Markdown `## References` / `## 参考文献` sections, matches `https://arxiv.org/abs/...` and pre-2007 arXiv IDs (`cs/0112017`), handles `pp. 100--115` double-dashes, and strips `【1】` / `（1）` markers.
- **Online verification & formatting improvements**:
  - Routes `10.48550/arXiv.*` DOIs directly to `_lookup_arxiv`.
  - Strips HTML/JATS markup (`<i>`, `<sub>`, `&amp;`) from Crossref/OpenAlex titles and venues.
  - Prevents `"110850-110850"` single-page duplication in OpenAlex results.
  - Accepts Crossref publication year matches across `published-print`, `published-online`, and `issued` to prevent false `MISMATCH`.
  - Separates `--doi` display flag from journal-mandated `doi_required` lint warnings.
  - Catches illegal full-width Chinese punctuation inside Chinese GB/T 7714 references and short duplicate CJK titles (`>= 4` chars).
  - Reconfigures `sys.stdin` to UTF-8 with an interactive TTY usage error when `--file` is omitted, adds `bib_text` to `--style bibtex --json`, escapes `|` and newlines in Markdown audit tables, uses `"佚名"` for authorless Chinese GB/T refs, includes `publisher` for `[M]` and `url` for `[EB/OL]`, adds `in ` for IEEE `@inproceedings`, and eliminates trailing commas when `year`/`pages` is empty in IEEE/AIAA.
- **CI & Docs**: Cross-platform CI matrix (`ubuntu-24.04` Python 3.9, `ubuntu-latest` / `windows-latest` / `macos-latest` Python 3.12) with CLI smoke checks, plus expanded `SKILL.md`, `README.md`, and `README_EN.md`.

## [1.0.0] - 2026-12-07

### Added
- Initial release of zero-dependency `cite-guard` CLI & AI Skill: Crossref/OpenAlex/arXiv verification, traffic-light audit report (`VERIFIED` / `MISMATCH` / `HALLUCINATED` / `UNREACHABLE` / `UNCHECKED`), metadata auto-enrichment, offline linter, GB/T 7714-2015 / IEEE / AIAA / Elsevier Numeric / Harvard / APA / BibTeX formatters, `journal-presets` integration, and native Word `.docx` exporter with hanging indent.

### Fixed
- Resolved P0 anti-hallucination, author/CJK matching, `UNREACHABLE` network error handling, no-enrichment-on-`MISMATCH`, UTF-8 BOM / JSON round-trip, BibTeX nested braces/hyphenated keys, plain-text parser, and ECMA-376 `.docx` XML ordering bugs.
