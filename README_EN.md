# cite-guard

**English** | [简体中文](./README.md)

> **Zero-dependency** academic citation verifier (anti-hallucination via Crossref / OpenAlex / arXiv), metadata enricher, linter, and journal-aware formatter (GB/T 7714-2015, IEEE, AIAA, Elsevier, Harvard/APA, clean BibTeX, and native Word `.docx` with hanging indent).

## Highlights

- **Anti-hallucination traffic-light audit**: Checks `.bib`, plain text, Markdown, or `.docx` reference sections against Crossref, OpenAlex, and arXiv (`🟢 VERIFIED` / `🟡 MISMATCH` / `🔴 HALLUCINATED`).
- **Auto-enrichment**: Backfills missing DOI, volume, issue, and page ranges from authoritative metadata.
- **Format & consistency linter**: Catches duplicate DOIs/titles, missing required DOIs, and full-width Chinese punctuation leaked into English citations.
- **Journal preset integration**: `--journal ieee-tro`, `--journal aiaa-jgcd`, `--journal automatica`, `--journal hkxb-cn` via [journal-presets](https://github.com/Xinhui-Luo/journal-presets).
- **Zero external dependencies**: Pure Python 3 standard library, including native `.docx` export with Times New Roman + SimSun (`宋体`) and hanging indent.

## Quick Start

```bash
git clone https://github.com/Xinhui-Luo/cite-guard.git
cd cite-guard

python3 scripts/cite_guard.py --file refs.bib --journal ieee-tro
python3 scripts/cite_guard.py --file manuscript.docx --journal hkxb-cn --docx refs_gb.docx --report audit.md
python3 scripts/cite_guard.py --file refs.bib --offline --style gbt7714 --docx refs.docx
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
