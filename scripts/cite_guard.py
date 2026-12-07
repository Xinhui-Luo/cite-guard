#!/usr/bin/env python3
"""
cite_guard.py — Zero-dependency academic reference verifier, metadata enricher,
and journal-aware citation formatter (GB/T 7714-2015, IEEE, AIAA, Elsevier,
Harvard/APA, clean BibTeX, and native Word .docx with hanging indent).

Uses only Python 3 standard library (urllib, json, re, difflib, zipfile, ElementTree).
"""

from __future__ import annotations

import argparse
import contextvars
import difflib
import html
import importlib.util
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

for _stream in (sys.stdin, sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parent

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
ET.register_namespace("w", W_NS)

USER_AGENT = "cite-guard/1.0 (https://github.com/Xinhui-Luo/cite-guard; academic-citation-verifier)"

DOI_RE = re.compile(r"\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b")
ARXIV_RE = re.compile(
    r"(?:(?:https?://)?arxiv\.org/(?:abs|pdf)/|arXiv[:\s]+)"
    r"((?:\d{4}\.\d{4,5}|[a-z-]+(?:\.[A-Za-z-]+)?/\d{7})(?:v\d+)?)(?:\.pdf)?"
    r"|arXiv(\d{4}\.\d{4,5}(?:v\d+)?)",
    re.IGNORECASE,
)
_ARXIV_DOI_RE = re.compile(r"^10\.48550/arXiv\.(.+)$", re.IGNORECASE)
URL_RE = re.compile(r"\b(https?://[^\s<>\"'\]\)】）]+)", re.IGNORECASE)
YEAR_RE = re.compile(r"\b(19\d{2}|20\d{2})\b")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")
_XML_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_HTML_TAG_RE = re.compile(r"<[^>]+>")
_NAME_PARTICLES = frozenset(
    {"van", "von", "de", "del", "della", "der", "den", "da", "di", "du", "la", "le", "lo", "st", "st.", "ter", "ten"}
)
_NAME_SUFFIXES = frozenset({"jr", "sr", "ii", "iii", "iv"})
_LATIN_EXTRA_FOLD = str.maketrans({"ø": "o", "Ø": "O", "ł": "l", "Ł": "L", "đ": "d", "Đ": "D", "ß": "ss"})
_HTTP_ERRORS: contextvars.ContextVar[list[str] | None] = contextvars.ContextVar("_HTTP_ERRORS", default=None)

_CANONICAL_CITATION_STYLES = frozenset({"gbt7714", "ieee", "aiaa", "elsevier-num", "harvard", "apa"})

_SECTION_NUM_PREFIX = (
    r"(?:#+\s*)?"
    r"(?:第[一二三四五六七八九十百\d]+[章节部分]\s*|"
    r"(?:[IVXLCDM]+|\d+(?:\.\d+)*)(?:[.、]\s*|\s+))?"
)
_REF_HEADING_RE = re.compile(
    r"^" + _SECTION_NUM_PREFIX + r"(?:references|bibliography|参\s*考\s*文\s*献)\s*[:：]?\s*$",
    re.IGNORECASE,
)
_REF_STOP_HEADING_RE = re.compile(
    r"^" + _SECTION_NUM_PREFIX + r"(?:"
    r"(?:致\s*谢|鸣\s*谢|acknowledg(?:e)?ments?|(?:author\s+|short\s+)?biograph(?:y|ies))\s*[:：]?\s*$"
    r"|(?:作\s*者\s*简\s*介|第一作者简介)\s*(?:[:：].*)?$"
    r"|appendi(?:x|ces)(?:\s*$|\s+[A-Z0-9]+(?:\b.*)?$|\s*[:：.\-—].*$)"
    r"|附\s*录(?:\s*$|\s*[A-Za-z0-9一二三四五六七八九十]+.*$|\s*[:：.\-—].*$)"
    r")",
    re.IGNORECASE,
)
_NUMBERED_REF_RE = re.compile(r"^(?:[\[\(【（]\d+[\]\)】）]\s*|\d+[.、\)]\s+)")

BUILTIN_JOURNAL_CIT_PRESETS: dict[str, dict[str, Any]] = {
    "cn-thesis-default": {"id": "cn-thesis-default", "style": "gbt7714", "doi_required": False, "order": "citation-order"},
    "hkxb-cn": {"id": "hkxb-cn", "style": "gbt7714", "doi_required": False, "order": "citation-order"},
    "aas-cn": {"id": "aas-cn", "style": "gbt7714", "doi_required": False, "order": "citation-order"},
    "yhxb-cn": {"id": "yhxb-cn", "style": "gbt7714", "doi_required": False, "order": "citation-order"},
    "robot-cn": {"id": "robot-cn", "style": "gbt7714", "doi_required": False, "order": "citation-order"},
    "ieee-tro": {"id": "ieee-tro", "style": "ieee", "doi_required": False, "order": "citation-order"},
    "ieee-tac": {"id": "ieee-tac", "style": "ieee", "doi_required": False, "order": "citation-order"},
    "ieee-ral": {"id": "ieee-ral", "style": "ieee", "doi_required": False, "order": "citation-order"},
    "ieee-tcst": {"id": "ieee-tcst", "style": "ieee", "doi_required": False, "order": "citation-order"},
    "ieee-taes": {"id": "ieee-taes", "style": "ieee", "doi_required": False, "order": "citation-order"},
    "aiaa-jgcd": {"id": "aiaa-jgcd", "style": "aiaa", "doi_required": True, "order": "citation-order"},
    "automatica": {"id": "automatica", "style": "harvard", "doi_required": False, "order": "alphabetical"},
    "ast": {"id": "ast", "style": "elsevier-num", "doi_required": True, "order": "citation-order"},
}

BUILTIN_JOURNAL_ALIASES: dict[str, str] = {
    "thesis": "cn-thesis-default",
    "cn-thesis": "cn-thesis-default",
    "学位论文": "cn-thesis-default",
    "毕业论文": "cn-thesis-default",
    "gbt7714": "cn-thesis-default",
    "gb/t 7714": "cn-thesis-default",
    "hkxb": "hkxb-cn",
    "航空学报": "hkxb-cn",
    "aas": "aas-cn",
    "自动化学报": "aas-cn",
    "yhxb": "yhxb-cn",
    "宇航学报": "yhxb-cn",
    "robot": "robot-cn",
    "机器人": "robot-cn",
    "tro": "ieee-tro",
    "t-ro": "ieee-tro",
    "ieee t-ro": "ieee-tro",
    "ieee transactions on robotics": "ieee-tro",
    "tac": "ieee-tac",
    "ieee tac": "ieee-tac",
    "ieee transactions on automatic control": "ieee-tac",
    "ral": "ieee-ral",
    "ra-l": "ieee-ral",
    "ieee ra-l": "ieee-ral",
    "tcst": "ieee-tcst",
    "ieee tcst": "ieee-tcst",
    "taes": "ieee-taes",
    "ieee taes": "ieee-taes",
    "jgcd": "aiaa-jgcd",
    "aiaa jgcd": "aiaa-jgcd",
    "journal of guidance, control, and dynamics": "aiaa-jgcd",
    "aut": "automatica",
    "aerospace science and technology": "ast",
}


@dataclass
class Reference:
    index: int = 0
    citekey: str = ""
    raw_text: str = ""
    entry_type: str = "article"  # article | inproceedings | book | phdthesis | misc | techreport
    title: str = ""
    authors: list[str] = field(default_factory=list)
    venue: str = ""  # journal or booktitle
    year: str = ""
    volume: str = ""
    issue: str = ""
    pages: str = ""
    publisher: str = ""
    doi: str = ""
    arxiv_id: str = ""
    url: str = ""
    # Verification & audit fields
    status: str = "UNCHECKED"  # VERIFIED | MISMATCH | HALLUCINATED | UNREACHABLE | UNCHECKED
    confidence: float = 0.0
    source_api: str = ""
    diffs: list[str] = field(default_factory=list)
    lint_warnings: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Journal preset resolution (integrates with sibling journal-presets repo)
# ---------------------------------------------------------------------------


def find_journal_presets_repo() -> Path | None:
    env_dir = (os.environ.get("JOURNAL_PRESETS_DIR") or "").strip()
    candidates: list[Path] = []
    if env_dir:
        candidates.append(Path(env_dir).expanduser())
    # Un-resolved symlink sibling (e.g., ~/.agents/skills/cite-guard/scripts/cite_guard.py -> ~/.agents/skills/journal-presets)
    unresolved_sibling = Path(os.path.abspath(__file__)).parent.parent.parent / "journal-presets"
    home = Path.home()
    candidates.extend(
        [
            unresolved_sibling,
            REPO_ROOT.parent / "journal-presets",
            REPO_ROOT / "journal-presets",
            home / ".agents" / "skills" / "journal-presets",
            home / ".mirasim" / "skills" / "journal-presets",
            home / ".claude" / "skills" / "journal-presets",
            home / ".gemini" / "config" / "skills" / "journal-presets",
            home / ".codex" / "skills" / "journal-presets",
            home / "journal-presets",
        ]
    )
    for c in candidates:
        if (c / "scripts" / "resolve_preset.py").is_file():
            return c
    return None


def _load_resolve_preset_module(jp_repo: Path) -> Any:
    script_path = jp_repo / "scripts" / "resolve_preset.py"
    mod_name = f"_cite_guard_resolve_preset_{abs(hash(str(script_path.resolve())))}"
    spec = importlib.util.spec_from_file_location(mod_name, script_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Unable to load resolve_preset.py from {script_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def resolve_journal_citation_preset(query: str) -> dict[str, Any]:
    jp_repo = find_journal_presets_repo()
    if jp_repo is not None:
        resolve_preset = _load_resolve_preset_module(jp_repo)
        preset = resolve_preset.find_preset(query)
        cit = preset.get("citation", {})
        canonical_style = str(cit.get("style") or "").strip().lower()
        if canonical_style in _CANONICAL_CITATION_STYLES:
            style = canonical_style
        else:
            style_raw = (canonical_style + " " + str(cit.get("style_name", "")) + " " + str(cit.get("csl", ""))).lower()
            if "7714" in style_raw or "gbt" in style_raw:
                style = "gbt7714"
            elif "aiaa" in style_raw:
                style = "aiaa"
            elif "ieee" in style_raw:
                style = "ieee"
            elif "harvard" in style_raw:
                style = "harvard"
            elif "apa" in style_raw:
                style = "apa"
            elif "elsevier" in style_raw:
                style = "elsevier-num"
            else:
                style = "ieee"
        return {
            "id": preset.get("id", query),
            "short_name": preset.get("short_name", query),
            "style": style,
            "doi_required": bool(cit.get("doi_required", False)),
            "order": cit.get("order", "citation-order"),
        }

    q = query.strip().lower()
    if q in BUILTIN_JOURNAL_CIT_PRESETS:
        return dict(BUILTIN_JOURNAL_CIT_PRESETS[q])
    alias_id = BUILTIN_JOURNAL_ALIASES.get(q)
    if alias_id and alias_id in BUILTIN_JOURNAL_CIT_PRESETS:
        return dict(BUILTIN_JOURNAL_CIT_PRESETS[alias_id])
    raise KeyError(f"Journal preset '{query}' not found.")


# ---------------------------------------------------------------------------
# Normalization & Author Name Helpers
# ---------------------------------------------------------------------------


def _normalize_doi(doi: str) -> str:
    s = (doi or "").strip()
    if not s:
        return ""
    s = re.sub(r"^(?:(?:https?://)?(?:dx\.)?doi\.org/|doi:\s*)", "", s, flags=re.IGNORECASE).strip()
    return s.rstrip(".,;)")


def _normalize_arxiv_id(arxiv_id: str) -> str:
    s = (arxiv_id or "").strip()
    if not s:
        return ""
    s = re.sub(r"^(?:https?://)?arxiv\.org/(?:abs|pdf)/", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"^(?:(?:https?://)?(?:dx\.)?doi\.org/)?10\.48550/arXiv\.", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"^arXiv[:\s]*", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\.pdf$", "", s, flags=re.IGNORECASE).strip()
    return s.rstrip(".,;)")


def _search_arxiv_id(text: str) -> str:
    m = ARXIV_RE.search(text or "")
    if not m:
        return ""
    return _normalize_arxiv_id(m.group(1) or m.group(2) or "")


def _extract_arxiv_from_doi(doi: str) -> str:
    norm = _normalize_doi(doi)
    m = _ARXIV_DOI_RE.match(norm)
    return _normalize_arxiv_id(m.group(1)) if m else ""


def _strip_markup(text: str) -> str:
    if not text:
        return ""
    cleaned = _HTML_TAG_RE.sub("", text)
    cleaned = html.unescape(cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def _is_wrapped_in_braces(s: str) -> bool:
    t = (s or "").strip()
    if len(t) < 2 or not (t.startswith("{") and t.endswith("}")):
        return False
    depth = 0
    for idx, ch in enumerate(t):
        if ch == "{" and (idx == 0 or t[idx - 1] != "\\"):
            depth += 1
        elif ch == "}" and (idx == 0 or t[idx - 1] != "\\"):
            depth -= 1
            if depth == 0 and idx < len(t) - 1:
                return False
    return depth == 0


_SINGLE_LATEX_CMD_RE = re.compile(r"^\\(?:[\"'`^~=.][A-Za-z{} \\]*|[A-Za-z]+(?:\{[A-Za-z\\]*\}|\s+[A-Za-z])?)$")


def _is_protected_author(name: str) -> bool:
    t = (name or "").strip()
    if not _is_wrapped_in_braces(t):
        return False
    inner = t[1:-1].strip()
    if not inner or _SINGLE_LATEX_CMD_RE.fullmatch(inner):
        return False
    return True


def _unwrap_protected_author(name: str) -> str:
    t = (name or "").strip()
    while _is_wrapped_in_braces(t):
        t = t[1:-1].strip()
    return re.sub(r"\s+", " ", t).strip()


def _display_author(name: str) -> str:
    return _unwrap_protected_author(name) if _is_protected_author(name) else (name or "").strip()


def _fold_accents(s: str) -> str:
    if not s:
        return ""
    decomposed = unicodedata.normalize("NFKD", s.translate(_LATIN_EXTRA_FOLD))
    return "".join(ch for ch in decomposed if unicodedata.category(ch) != "Mn")


def _is_initial_token(tok: str) -> bool:
    t = tok.strip()
    if not t:
        return False
    return bool(re.fullmatch(r"[A-Z]\.?|(?:[A-Z]\.?[-.])+[A-Z]\.?", t))


def _title_case_surname(s: str) -> str:
    if not s:
        return ""
    alpha = [c for c in s if c.isalpha()]
    if alpha and all(c.isupper() for c in alpha):
        return "-".join(
            " ".join(w[0].upper() + w[1:].lower() if w else "" for w in part.split(" "))
            for part in s.split("-")
        )
    return s


def _parse_author_name(name: str) -> tuple[str, str]:
    """Parse an author name into (surname, given).

    Supports:
    - Protected/corporate authors ('{NASA}', '{National Aeronautics and Space Administration}') -> (full_name, '')
    - CJK names ('张三', '欧阳修') -> (full_name, '')
    - BibTeX/APA 'Last, First Middle' ('Kalman, Rudolf Emil') -> ('Kalman', 'Rudolf Emil')
    - GB/T 7714 ALL-CAPS surname-first ('KALMAN R E', 'SMITH J', 'VAN DER BERG A B')
    - Standard 'First Middle Last' ('Rudolf Emil Kalman', 'R.E. Kalman', 'John Smith')
    - Empty/whitespace strings -> ('', '')
    """
    if _is_protected_author(name):
        return (_unwrap_protected_author(name), "")
    s = re.sub(r"\s+", " ", (name or "").replace("{", "").replace("}", "")).strip()
    if not s:
        return ("", "")
    if CJK_RE.search(s):
        return (s, "")

    if "," in s:
        parts = [p.strip() for p in s.split(",")]
        if len(parts) >= 3 and parts[1].rstrip(".").lower() in _NAME_SUFFIXES:
            surname_raw, given = parts[0], parts[2]
        else:
            surname_raw, given = parts[0], parts[1]
        surname = _title_case_surname(surname_raw.strip(" ."))
        return (surname, given.strip())

    tokens = s.split()
    if len(tokens) == 1:
        return (_title_case_surname(tokens[0].strip(".")), "")

    # Strip trailing generational suffix (e.g. 'John Smith Jr.')
    if len(tokens) >= 3 and tokens[-1].rstrip(".").lower() in _NAME_SUFFIXES:
        tokens = tokens[:-1]

    # GB/T 7714 surname-first with trailing uppercase initials:
    # e.g. 'KALMAN R E', 'SMITH J', 'VAN DER BERG A B', 'Kalman R E'
    if _is_initial_token(tokens[-1]) and not _is_initial_token(tokens[0]):
        split_idx = len(tokens) - 1
        while split_idx > 1 and _is_initial_token(tokens[split_idx - 1]):
            split_idx -= 1
        surname_raw = " ".join(tokens[:split_idx])
        given = " ".join(tokens[split_idx:])
        return (_title_case_surname(surname_raw), given)

    # Pinyin / GB/T ALL-CAPS surname followed by mixed-case given name (e.g. 'ZHANG San')
    first_alpha = [c for c in tokens[0] if c.isalpha()]
    if (
        not _is_initial_token(tokens[0])
        and first_alpha
        and all(c.isupper() for c in first_alpha)
        and any(any(c.islower() for c in t) for t in tokens[1:])
    ):
        split_idx = 1
        while split_idx < len(tokens) - 1:
            ta = [c for c in tokens[split_idx] if c.isalpha()]
            if ta and all(c.isupper() for c in ta) and not _is_initial_token(tokens[split_idx]):
                split_idx += 1
            else:
                break
        surname_raw = " ".join(tokens[:split_idx])
        given = " ".join(tokens[split_idx:])
        return (_title_case_surname(surname_raw), given)

    # Standard Western 'First Middle [particles] Last'
    surname_start = len(tokens) - 1
    while surname_start > 1 and tokens[surname_start - 1].lower() in _NAME_PARTICLES:
        surname_start -= 1
    surname_raw = " ".join(tokens[surname_start:])
    given = " ".join(tokens[:surname_start])
    return (_title_case_surname(surname_raw), given)


def _norm_surname(name: str) -> str:
    surname, _ = _parse_author_name(name)
    if not surname:
        return ""
    folded = _fold_accents(surname).lower()
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", folded)


def _extract_initials(given: str) -> list[str]:
    if not given:
        return []
    out: list[str] = []
    for tok in re.split(r"[\s.\-]+", given.strip()):
        for ch in tok:
            if ch.isalpha():
                out.append(ch.upper())
                break
    return out


# ---------------------------------------------------------------------------
# Input Parsers: BibTeX, Plain Text / Markdown, Word .docx, JSON
# ---------------------------------------------------------------------------


_LATEX_COMBINING_PUNCT: dict[str, str] = {
    '"': "\u0308",
    "'": "\u0301",
    "`": "\u0300",
    "^": "\u0302",
    "~": "\u0303",
    "=": "\u0304",
    ".": "\u0307",
}
_LATEX_COMBINING_LETTER: dict[str, str] = {
    "c": "\u0327",
    "v": "\u030c",
    "u": "\u0306",
    "H": "\u030b",
    "r": "\u030a",
    "k": "\u0328",
    "d": "\u0323",
    "b": "\u0331",
}
_LATEX_SPECIAL_LETTERS: dict[str, str] = {
    "o": "ø",
    "O": "Ø",
    "l": "ł",
    "L": "Ł",
    "ae": "æ",
    "AE": "Æ",
    "oe": "œ",
    "OE": "Œ",
    "aa": "å",
    "AA": "Å",
    "ss": "ß",
    "i": "i",
    "j": "j",
}
_LATEX_ACCENT_PUNCT_RE = re.compile(
    r"\{\\([\"'`^~=.])\s*(?:\{\\([ij])\}|\\([ij])|\{([A-Za-z])\}|([A-Za-z]))\}"
    r"|(?<!\\)\\([\"'`^~=.])\s*(?:\{\\([ij])\}|\\([ij])|\{([A-Za-z])\}|([A-Za-z]))"
)
_LATEX_ACCENT_LETTER_RE = re.compile(
    r"\{\\([cvuHrkdb])(?:\s*\{(?:\\([ij])|([A-Za-z]))\}|\s+(?:\\([ij])|([A-Za-z])))\}"
    r"|(?<!\\)\\([cvuHrkdb])(?:\s*\{(?:\\([ij])|([A-Za-z]))\}|\s+(?:\\([ij])|([A-Za-z]))\b)"
)
_LATEX_SPECIAL_LETTER_RE = re.compile(
    r"\{\\(ae|AE|oe|OE|aa|AA|ss|[oOlL])(?:\{\})?\}"
    r"|(?<!\\)\\(ae|AE|oe|OE|aa|AA|ss|[oOlL])(?:\{\}|(?![A-Za-z]))"
)


def _decode_latex(text: str) -> str:
    """Decode common LaTeX accents, special letters, and symbol escapes to Unicode."""
    if not text:
        return ""
    s = text

    def _repl_punct(m: re.Match[str]) -> str:
        cmd = m.group(1) or m.group(6)
        base = m.group(2) or m.group(3) or m.group(4) or m.group(5) or m.group(7) or m.group(8) or m.group(9) or m.group(10)
        return unicodedata.normalize("NFC", base + _LATEX_COMBINING_PUNCT[cmd])

    def _repl_letter(m: re.Match[str]) -> str:
        cmd = m.group(1) or m.group(6)
        base = m.group(2) or m.group(3) or m.group(4) or m.group(5) or m.group(7) or m.group(8) or m.group(9) or m.group(10)
        return unicodedata.normalize("NFC", base + _LATEX_COMBINING_LETTER[cmd])

    def _repl_special(m: re.Match[str]) -> str:
        key = m.group(1) or m.group(2)
        return _LATEX_SPECIAL_LETTERS[key]

    s = _LATEX_ACCENT_PUNCT_RE.sub(_repl_punct, s)
    s = _LATEX_ACCENT_LETTER_RE.sub(_repl_letter, s)
    s = _LATEX_SPECIAL_LETTER_RE.sub(_repl_special, s)
    s = re.sub(r"(?<!\\)\\([&%_#$])", r"\1", s)
    s = re.sub(r"(?<!\\)~", " ", s)
    return s


def _strip_outer_bib_delimiters(val: str) -> str:
    s = (val or "").strip()
    if len(s) >= 2 and s[0] == "{" and s[-1] == "}":
        if _is_wrapped_in_braces(s):
            return s[1:-1]
        return s
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return s[1:-1]
    return s


def _clean_bib_val(val: str, decode_latex: bool = True) -> str:
    s = _strip_outer_bib_delimiters(val)
    if decode_latex:
        s = _decode_latex(s)
    while True:
        nxt = re.sub(r"\{([^{}]*)\}", r"\1", s)
        if nxt == s:
            break
        s = nxt
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _split_authors_bib(raw: str) -> list[str]:
    s = (raw or "").strip()
    if not s:
        return []
    parts: list[str] = []
    depth = 0
    start = 0
    i = 0
    n = len(s)
    and_re = re.compile(r"\s+and\s+", re.IGNORECASE)
    while i < n:
        ch = s[i]
        if ch == "{" and (i == 0 or s[i - 1] != "\\"):
            depth += 1
            i += 1
        elif ch == "}" and (i == 0 or s[i - 1] != "\\"):
            depth = max(0, depth - 1)
            i += 1
        elif depth == 0:
            am = and_re.match(s, i)
            if am:
                parts.append(s[start:i].strip())
                i = am.end()
                start = i
                continue
            i += 1
        else:
            i += 1
    parts.append(s[start:].strip())

    result: list[str] = []
    for p in parts:
        if not p:
            continue
        if _is_protected_author(p):
            cleaned_inner = _clean_bib_val(p[1:-1], decode_latex=True)
            if cleaned_inner:
                result.append(f"{{{cleaned_inner}}}")
        else:
            cleaned = _clean_bib_val(p, decode_latex=True)
            if cleaned:
                result.append(cleaned)
    return result


def _is_escaped_char(text: str, idx: int) -> bool:
    bs = 0
    j = idx - 1
    while j >= 0 and text[j] == "\\":
        bs += 1
        j -= 1
    return (bs % 2) == 1


def parse_bibtex(text: str) -> list[Reference]:
    refs: list[Reference] = []
    header_re = re.compile(r"@(\w+)\s*([{(])")
    key_at_re = re.compile(r"([A-Za-z_][A-Za-z0-9_:-]*)\s*=\s*")
    pos = 0
    n = len(text)
    idx = 0

    while pos < n:
        ch = text[pos]
        # Skip % line comments outside entries (not \%)
        if ch == "%" and not _is_escaped_char(text, pos):
            nl = text.find("\n", pos)
            pos = n if nl == -1 else nl + 1
            continue
        if ch != "@":
            pos += 1
            continue

        hm = header_re.match(text, pos)
        if not hm:
            pos += 1
            continue

        entry_type = hm.group(1).lower()
        open_delim = hm.group(2)
        close_delim = "}" if open_delim == "{" else ")"

        # Balance delimiters from opening brace/paren for BOTH skipped directives and entries
        depth = 1
        i = hm.end()
        while i < n and depth > 0:
            c = text[i]
            if c == open_delim and not _is_escaped_char(text, i):
                depth += 1
            elif c == close_delim and not _is_escaped_char(text, i):
                depth -= 1
            i += 1
        entry_end = i
        inner = text[hm.end() : entry_end - (1 if depth == 0 else 0)]
        entry_raw = text[pos:entry_end].strip()
        pos = entry_end

        if entry_type in ("comment", "preamble", "string"):
            continue

        comma_idx = inner.find(",")
        if comma_idx == -1:
            continue
        citekey = inner[:comma_idx].strip()
        if not citekey or any(c.isspace() for c in citekey):
            continue
        body = inner[comma_idx + 1 :]

        # Parse key = value pairs (support hyphenated keys like short-title, pub-year)
        raw_fields: dict[str, str] = {}
        fields: dict[str, str] = {}
        f_pos = 0
        n_body = len(body)
        while f_pos < n_body:
            # Skip whitespace, commas, and % line comments between fields
            while f_pos < n_body:
                c = body[f_pos]
                if c in " \t\r\n,":
                    f_pos += 1
                elif c == "%" and not _is_escaped_char(body, f_pos):
                    nl = body.find("\n", f_pos)
                    f_pos = n_body if nl == -1 else nl + 1
                else:
                    break
            if f_pos >= n_body:
                break

            km = key_at_re.match(body, f_pos)
            if not km:
                nl = body.find("\n", f_pos)
                comma = body.find(",", f_pos)
                next_stops = [p for p in (nl, comma) if p != -1]
                f_pos = (min(next_stops) + 1) if next_stops else n_body
                continue

            k = km.group(1).lower()
            v_start = km.end()
            if v_start >= n_body:
                break
            v_ch = body[v_start]
            if v_ch == "{":
                d = 1
                j = v_start + 1
                while j < n_body and d > 0:
                    if body[j] == "{" and not _is_escaped_char(body, j):
                        d += 1
                    elif body[j] == "}" and not _is_escaped_char(body, j):
                        d -= 1
                    j += 1
                val = body[v_start:j]
                f_pos = j
            elif v_ch == '"':
                j = v_start + 1
                while j < n_body and not (body[j] == '"' and not _is_escaped_char(body, j)):
                    j += 1
                val = body[v_start : j + 1]
                f_pos = j + 1
            else:
                j = v_start
                while j < n_body and body[j] not in ",\n\r":
                    j += 1
                val = body[v_start:j]
                f_pos = j

            raw_fields[k] = val
            if k in ("url", "doi", "eprint"):
                cleaned_raw = _strip_outer_bib_delimiters(val).strip()
                while _is_wrapped_in_braces(cleaned_raw):
                    cleaned_raw = cleaned_raw[1:-1].strip()
                fields[k] = cleaned_raw
            else:
                fields[k] = _clean_bib_val(val, decode_latex=True)

        idx += 1
        doi_clean = _normalize_doi(fields.get("doi", ""))
        url_val = fields.get("url", "")

        # Handle howpublished (support \url{...} or plain text for @misc)
        howpub_raw = _strip_outer_bib_delimiters(raw_fields.get("howpublished", "")).strip()
        howpub_text = ""
        if howpub_raw:
            url_cmd_m = re.fullmatch(r"\\url\{([^{}]+)\}", howpub_raw)
            if url_cmd_m:
                if not url_val:
                    url_val = url_cmd_m.group(1).strip()
            elif re.fullmatch(r"https?://\S+", howpub_raw, re.IGNORECASE):
                if not url_val:
                    url_val = howpub_raw
            else:
                # Extract embedded \url{...} if present
                emb_url = re.search(r"\\url\{([^{}]+)\}", howpub_raw)
                if emb_url and not url_val:
                    url_val = emb_url.group(1).strip()
                howpub_text = _clean_bib_val(re.sub(r"\\url\{([^{}]+)\}", r"\1", howpub_raw), decode_latex=True)

        arxiv = _normalize_arxiv_id(fields.get("eprint", ""))
        if not arxiv:
            arxiv = _search_arxiv_id(
                " ".join([fields.get("journal", ""), url_val, howpub_raw, howpub_text])
            )
        if not arxiv and doi_clean:
            arxiv = _extract_arxiv_from_doi(doi_clean)

        # Preserve corporate {...} authors before stripping braces; fallback to editor for edited books/proceedings
        raw_people = _strip_outer_bib_delimiters(raw_fields.get("author", ""))
        if not raw_people.strip():
            raw_people = _strip_outer_bib_delimiters(raw_fields.get("editor", ""))
        authors = _split_authors_bib(raw_people)

        venue = (
            fields.get("journal")
            or fields.get("booktitle")
            or fields.get("school")
            or fields.get("institution")
            or howpub_text
            or ""
        )

        refs.append(
            Reference(
                index=idx,
                citekey=citekey,
                raw_text=entry_raw,
                entry_type=entry_type,
                title=fields.get("title", ""),
                authors=authors,
                venue=venue,
                year=fields.get("year", ""),
                volume=fields.get("volume", ""),
                issue=fields.get("number") or fields.get("issue") or "",
                pages=re.sub(r"(?:--|[–—])", "-", fields.get("pages", "")),
                publisher=fields.get("publisher", ""),
                doi=doi_clean,
                arxiv_id=arxiv,
                url=url_val,
            )
        )
    return refs


def _extract_year(cleaned: str) -> str:
    """Extract publication year while ignoring arXiv IDs, access dates, page ranges, and DOIs."""
    src = cleaned
    src = ARXIV_RE.sub(" ", src)
    src = DOI_RE.sub(" ", src)
    src = re.sub(r"\[\s*\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\s*\]", " ", src)
    src = re.sub(r"\bpp?\.?\s*\d+\s*(?:--|[-–—])\s*\d+\b", " ", src, flags=re.IGNORECASE)
    src = re.sub(r"[:：]\s*\d+\s*(?:--|[-–—])\s*\d+\b", " ", src)
    src = re.sub(r"\b\d{4}\s*(?:--|[-–—])\s*\d{4}\b", " ", src)
    years = YEAR_RE.findall(src)
    return years[-1] if years else ""


def _is_initials_segment(seg: str) -> bool:
    tokens = [t for t in re.split(r"[\s]+", seg.strip()) if t]
    if not tokens:
        return False
    return all(_is_initial_token(t) for t in tokens)


def _split_plain_authors(raw: str) -> list[str]:
    s = (raw or "").strip(" ,;:，、")
    s = re.sub(r"(?<!\b[A-Z])\.$", "", s).strip(" ,;:，、")
    if not s:
        return []
    s = re.sub(r"(?:[,，、]\s*|\s+)(?:et\s+al\.?|等)\s*$", "", s, flags=re.IGNORECASE).strip(" ,;:，、")
    s = re.sub(r"(?<!\b[A-Z])\.$", "", s).strip(" ,;:，、")
    if not s:
        return []
    if CJK_RE.search(s):
        return [
            a.strip()
            for a in re.split(r"[,，、]|(?:\s+(?:and|&|和)\s+)", s)
            if a.strip() and a.strip().lower() not in ("等", "et al", "et al.")
        ]
    if ";" in s:
        return [a.strip() for a in s.split(";") if a.strip() and a.strip().lower() not in ("et al", "et al.")]

    chunks = re.split(r"(?:,\s*(?:and|&)\s+|\s+(?:and|&)\s+|\s*&\s*)", s, flags=re.IGNORECASE)
    result: list[str] = []
    for chunk in chunks:
        chunk = chunk.strip(" ,")
        if not chunk:
            continue
        pieces = [p.strip() for p in chunk.split(",") if p.strip()]
        if not pieces:
            continue
        i = 0
        while i < len(pieces):
            cur = pieces[i]
            if cur.lower() in ("et al", "et al."):
                i += 1
                continue
            if cur.rstrip(".").lower() in _NAME_SUFFIXES and result:
                result[-1] = f"{result[-1]}, {cur}"
                i += 1
                continue
            if i + 1 < len(pieces) and _is_initials_segment(pieces[i + 1]) and not _is_initials_segment(cur):
                result.append(f"{cur}, {pieces[i + 1]}")
                i += 2
                continue
            if len(pieces) == 2 and i == 0 and len(cur.split()) == 1 and not _is_initials_segment(cur):
                result.append(f"{cur}, {pieces[1]}")
                i += 2
                continue
            result.append(cur)
            i += 1
    return [a for a in result if a and a.lower() not in ("et al", "et al.", "等")]


def _split_author_and_title(head: str) -> tuple[str, str]:
    """Split 'Authors. Title' while preserving initials ('J. Smith.') and decimals ('ROS 2.0')."""
    s = head.strip()
    if not s:
        return ("", "")
    # Find candidate sentence boundaries: '.' followed by whitespace, or '。' followed by optional whitespace
    boundaries = [m for m in re.finditer(r"\.\s+|。\s*", s)]
    if not boundaries:
        return ("", s)
    if len(boundaries) == 1:
        m = boundaries[0]
        return (s[: m.start()].strip(), s[m.end() :].strip())

    for m in boundaries:
        before = s[: m.start()].strip()
        if not before:
            continue
        tokens = before.split()
        last_tok = tokens[-1]
        # Skip single-letter initial at start or preceded by another initial/conjunction
        # (e.g. 'J. Smith. Title', 'R. E. Kalman. Title'), but DO stop on 'SMITH J. Title' or 'Smith, J. Title'
        if re.fullmatch(r"[A-Z]", last_tok):
            if len(tokens) == 1:
                continue
            prev_tok = tokens[-2]
            if _is_initial_token(prev_tok) or prev_tok.lower() in ("and", "&"):
                continue
        return (before, s[m.end() :].strip())

    m = boundaries[0]
    return (s[: m.start()].strip(), s[m.end() :].strip())


def _extract_venue_from_rest(rest: str) -> str:
    s = (rest or "").strip()
    if not s:
        return ""
    if re.match(r"^(?:https?://|doi:|arXiv:|[\(\[]\d{4}|(?:19|20)\d{2}(?:\s*[.,]|\s+arXiv|\s*$))", s, re.IGNORECASE):
        return ""
    v_m = re.match(r"^([^,，:：]{2,})", s)
    if not v_m:
        return ""
    cand = v_m.group(1).strip(" .,*_，,")
    cand = re.sub(r"\s*\.?\s*(?:doi:|arXiv:).*$", "", cand, flags=re.IGNORECASE).strip(" .,*_")
    cand = re.sub(r"\s+\d+\s*(?:\([^)]+\)\s*)?(?:\((?:19|20)\d{2}\).*|$)", "", cand).strip(" .,*_")
    cand = re.sub(r"\s+\(?(?:19|20)\d{2}\)?(?:\s*\([^)]+\))?.*$", "", cand).strip(" .,*_")
    if not cand or re.fullmatch(r"\d+", cand) or re.match(r"^(?:https?://|doi:|arXiv:)", cand, re.IGNORECASE):
        return ""
    return cand


def parse_plain_reference_line(line: str, index: int) -> Reference:
    raw = line.strip()
    # Strip optional Markdown list bullet, then leading [1], (1), 【1】, （1）, 1., 1、, 1)
    cleaned = re.sub(r"^[-*•]\s+", "", raw).strip()
    cleaned = re.sub(r"^(?:\[\d+\]|\(\d+\)|【\d+】|（\d+）|\d+[.、\)])\s*", "", cleaned).strip()

    doi_m = DOI_RE.search(cleaned)
    doi = _normalize_doi(doi_m.group(1)) if doi_m else ""
    arxiv = _search_arxiv_id(cleaned)
    if not arxiv and doi:
        arxiv = _extract_arxiv_from_doi(doi)
    url = ""
    for um in URL_RE.finditer(cleaned):
        cand_url = um.group(1).rstrip(".,;)")
        if not re.match(r"^https?://(?:dx\.)?doi\.org/", cand_url, re.IGNORECASE):
            url = cand_url
            break
    year = _extract_year(cleaned)

    entry_type = "article"
    if "[C]" in cleaned or "Proc." in cleaned or "Proceedings" in cleaned or "Conference" in cleaned:
        entry_type = "inproceedings"
    elif "[D]" in cleaned or "Thesis" in cleaned or "Dissertation" in cleaned:
        entry_type = "phdthesis"
    elif "[M]" in cleaned:
        entry_type = "book"
    elif "[R]" in cleaned:
        entry_type = "techreport"
    elif "[EB/OL]" in cleaned or arxiv:
        entry_type = "misc"

    title = ""
    authors: list[str] = []
    venue = ""

    # Pattern 1: Quoted title ("Title," or “Title”)
    q_m = re.search(r'[“"]([^”"]{8,})[”"]', cleaned)
    gb_type_m = re.search(r"\[([A-Z]+(?:/[A-Z]+)?)\](?:\s*//\s*|[.。]\s*|\s*$)", cleaned)
    apa_m = re.match(
        r'^([^"“”\d]+?)\s*\(((?:19|20)\d{2}[a-z]?|n\.d\.)\)[.,]?\s+(?!\d)(.+)$',
        cleaned,
    )

    if q_m:
        title = q_m.group(1).rstrip(".,;，。；").strip()
        prefix = cleaned[: q_m.start()].rstrip(" ,，、")
        prefix_year_m = re.search(r"\s*\(((?:19|20)\d{2})[a-z]?\)\s*$", prefix)
        if prefix_year_m:
            year = prefix_year_m.group(1)
            prefix = prefix[: prefix_year_m.start()].rstrip(" ,，、")
        if prefix:
            authors = _split_plain_authors(prefix)
        suffix = cleaned[q_m.end() :].lstrip(" ,.，、")
        venue = _extract_venue_from_rest(suffix)
    elif gb_type_m:
        # Pattern 2: GB/T 7714 style (supports [J]. Venue, [C]//Venue, and decimals like ROS 2.0)
        head = cleaned[: gb_type_m.start()].strip()
        rest = cleaned[gb_type_m.end() :].strip()
        author_part, title = _split_author_and_title(head)
        if author_part:
            authors = _split_plain_authors(author_part)
        venue = _extract_venue_from_rest(rest)
    elif apa_m:
        # Pattern 3: APA / Harvard style: Author (Year). Title. Venue
        author_part = apa_m.group(1).strip()
        apa_year = apa_m.group(2)
        if apa_year.lower() != "n.d.":
            year = apa_year[:4]
        authors = _split_plain_authors(author_part)
        rest = apa_m.group(3).strip()
        sq_m = re.match(r"^['‘]([^'’]{4,})['’][.,]?\s*(.*)$", rest)
        if sq_m:
            title = sq_m.group(1).rstrip(".,;").strip()
            venue = _extract_venue_from_rest(sq_m.group(2))
        else:
            t_m = re.match(r"^(.+?)[.。?!](?:\s+(.*)|$)", rest)
            if t_m:
                title = t_m.group(1).strip()
                venue = _extract_venue_from_rest(t_m.group(2) or "")
            else:
                title = rest
    else:
        # Pattern 4: Untyped 'Authors. Title. Venue' (preserves decimal numbers like ROS 2.0)
        author_part, remainder = _split_author_and_title(cleaned)
        if author_part and remainder:
            authors = _split_plain_authors(author_part)
            t_m = re.match(r"^(.+?)[.。](?:\s+(.*)|$)", remainder)
            if t_m:
                title = t_m.group(1).strip()
                venue = _extract_venue_from_rest(t_m.group(2) or "")
            else:
                title = remainder
        else:
            title = cleaned

    # Extract volume(issue): pages (avoiding misinterpreting '2024(3): 120-132' as volume=2024)
    vol, iss, pages = "", "", ""
    page_pat = r"([0-9A-Za-z]+(?:--|[-–—])[0-9A-Za-z]+|\d+)"
    vip = re.search(rf"(\d+)\s*\(([^)]+)\)\s*[:：]\s*{page_pat}", cleaned)
    if vip:
        cand_vol = vip.group(1)
        before_vip = cleaned[: vip.start()]
        if year and cand_vol == year and not re.search(rf"\b{re.escape(year)}\s*[,，]\s*$", before_vip):
            iss = vip.group(2)
        else:
            vol = cand_vol
            iss = vip.group(2)
        pages = re.sub(r"(?:--|[–—])", "-", vip.group(3))
    else:
        # APA/Harvard: '39(2), 100-115' or Elsevier: '10 (2) (2024) 100-115'
        els_m = re.search(rf"\b(\d+)\s*\(([^)]+)\)\s*\((?:19|20)\d{{2}}\)\s*{page_pat}", cleaned)
        apa_vip = re.search(rf"\b(\d+)\s*\(([^)]+)\)\s*[,，]\s*{page_pat}", cleaned)
        apa_ip = re.search(rf"[,，]\s*\(([^)]+)\)\s*[,，]\s*{page_pat}", cleaned)
        if els_m:
            vol, iss, pages = els_m.group(1), els_m.group(2), re.sub(r"(?:--|[–—])", "-", els_m.group(3))
        elif apa_vip:
            cand_vol = apa_vip.group(1)
            before_vip = cleaned[: apa_vip.start()]
            if year and cand_vol == year and not re.search(rf"\b{re.escape(year)}\s*[,，]\s*$", before_vip):
                iss = apa_vip.group(2)
            else:
                vol = cand_vol
                iss = apa_vip.group(2)
            pages = re.sub(r"(?:--|[–—])", "-", apa_vip.group(3))
        elif apa_ip:
            iss = apa_ip.group(1)
            pages = re.sub(r"(?:--|[–—])", "-", apa_ip.group(2))
        else:
            vm = re.search(r"vol\.\s*(\d+)", cleaned, re.IGNORECASE)
            nm = re.search(r"no\.\s*(\d+)", cleaned, re.IGNORECASE)
            pm = re.search(rf"pp?\.\s*{page_pat}", cleaned, re.IGNORECASE)
            if vm:
                vol = vm.group(1)
            if nm:
                iss = nm.group(1)
            if pm:
                pages = re.sub(r"(?:--|[–—])", "-", pm.group(1))
            else:
                # GB/T conference/year pages: '2023: 100-105'
                yp_m = re.search(r"(?:19|20)\d{2}\s*[:：]\s*(\d+(?:--|[-–—])\d+|\d+)", cleaned)
                if yp_m:
                    pages = re.sub(r"(?:--|[–—])", "-", yp_m.group(1))

    return Reference(
        index=index,
        raw_text=raw,
        entry_type=entry_type,
        title=title,
        authors=authors,
        venue=venue,
        year=year,
        volume=vol,
        issue=iss,
        pages=pages,
        doi=doi,
        arxiv_id=arxiv,
        url=url,
    )


def _slice_reference_section(lines: list[str], stop_on_md_heading: bool = False) -> tuple[bool, list[str]]:
    """Locate the References / 参考文献 section and slice up to trailing sections."""
    heading_indices = [i for i, ln in enumerate(lines) if _REF_HEADING_RE.match(ln)]
    if not heading_indices:
        return (False, lines)

    # Prefer the last matching heading that has non-empty content (skips bare TOC lines)
    chosen_slice: list[str] = []
    for h_idx in reversed(heading_indices):
        is_md = lines[h_idx].startswith("#")
        section: list[str] = []
        for ln in lines[h_idx + 1 :]:
            if _REF_STOP_HEADING_RE.match(ln):
                break
            if (stop_on_md_heading or is_md) and re.match(r"^#+\s+", ln):
                break
            section.append(ln)
        if section:
            chosen_slice = section
            break
    return (True, chosen_slice)


def parse_plain_text(text: str) -> list[Reference]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    found_heading, section_lines = _slice_reference_section(lines, stop_on_md_heading=True)
    if found_heading:
        filtered = section_lines
    else:
        filtered = [ln for ln in lines if not _REF_HEADING_RE.match(ln)]
    return [parse_plain_reference_line(ln, idx) for idx, ln in enumerate(filtered, 1)]


def parse_docx_references(path: Path) -> list[Reference]:
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    paras: list[str] = []
    for p in root.findall(f".//{_w('p')}"):
        txt = "".join(t.text or "" for t in p.findall(f".//{_w('t')}")).strip()
        if txt:
            paras.append(txt)

    found_heading, ref_paras = _slice_reference_section(paras, stop_on_md_heading=False)
    if not found_heading:
        ref_paras = [txt for txt in paras if _NUMBERED_REF_RE.match(txt)]
    return [parse_plain_reference_line(ln, idx) for idx, ln in enumerate(ref_paras, 1)]


def _ref_from_dict(item: dict[str, Any], idx: int) -> Reference:
    allowed = {
        k: (list(v) if isinstance(v, list) else v)
        for k, v in item.items()
        if k in Reference.__dataclass_fields__ and k != "index"
    }
    raw_idx = item.get("index")
    final_idx = raw_idx if isinstance(raw_idx, int) and not isinstance(raw_idx, bool) and raw_idx > 0 else idx
    return Reference(index=final_idx, **allowed)


def load_references(path: Path | None, raw_text: str | None = None) -> list[Reference]:
    if path is not None:
        ext = path.suffix.lower()
        if ext == ".docx":
            return parse_docx_references(path)
        content = path.read_text(encoding="utf-8-sig")
        if ext == ".json":
            data = json.loads(content)
            items = data if isinstance(data, list) else (data.get("references", []) if isinstance(data, dict) else [])
            refs = []
            for idx, item in enumerate(items, 1):
                if isinstance(item, str):
                    refs.append(parse_plain_reference_line(item, idx))
                elif isinstance(item, dict):
                    refs.append(_ref_from_dict(item, idx))
            return refs
        if ext == ".bib" or "@" in content and "{" in content and re.search(r"@\w+\s*\{", content):
            return parse_bibtex(content)
        return parse_plain_text(content)

    assert raw_text is not None
    raw_text = raw_text.lstrip("\ufeff")
    if raw_text.strip().startswith(("[", "{")):
        try:
            data = json.loads(raw_text)
            items = data if isinstance(data, list) else (data.get("references", []) if isinstance(data, dict) else [])
            if isinstance(items, list) and items and isinstance(items[0], (dict, str)):
                return [
                    parse_plain_reference_line(item, idx) if isinstance(item, str) else _ref_from_dict(item, idx)
                    for idx, item in enumerate(items, 1)
                ]
        except json.JSONDecodeError:
            pass
    if re.search(r"@\w+\s*\{", raw_text):
        return parse_bibtex(raw_text)
    return parse_plain_text(raw_text)


# ---------------------------------------------------------------------------
# Online Verification (Crossref + OpenAlex + arXiv) — stdlib urllib
# ---------------------------------------------------------------------------


def _record_http_error(msg: str) -> None:
    sink = _HTTP_ERRORS.get()
    if sink is not None:
        sink.append(msg)


def _http_get_bytes(
    url: str,
    accept: str | None = None,
    timeout: int = 12,
    max_retries: int = 2,
    retry_backoff: float = 0.25,
) -> bytes | None:
    headers = {"User-Agent": USER_AGENT}
    if accept:
        headers["Accept"] = accept
    host = urllib.parse.urlparse(url).netloc or url
    for attempt in range(max_retries + 1):
        req = urllib.request.Request(url, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read()
        except urllib.error.HTTPError as exc:
            code = exc.code
            try:
                exc.close()
            except Exception:
                pass
            if code in (404, 400):
                return None
            if code in (408, 429) or 500 <= code < 600:
                if attempt < max_retries:
                    time.sleep(retry_backoff * (attempt + 1))
                    continue
                _record_http_error(f"HTTP {code} from {host}")
                return None
            _record_http_error(f"HTTP {code} from {host}")
            return None
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            _record_http_error(f"Network error contacting {host}: {exc}")
            return None
        except Exception as exc:
            _record_http_error(f"Unexpected error contacting {host}: {exc}")
            return None
    return None


def _http_get_json(url: str, timeout: int = 12) -> dict[str, Any] | None:
    raw = _http_get_bytes(url, accept="application/json", timeout=timeout)
    if raw is None:
        return None
    try:
        data = json.loads(raw.decode("utf-8", errors="replace"))
        return data if isinstance(data, dict) else None
    except json.JSONDecodeError as exc:
        host = urllib.parse.urlparse(url).netloc or url
        _record_http_error(f"Invalid JSON from {host}: {exc}")
        return None


def _http_get_text(url: str, timeout: int = 12) -> str | None:
    raw = _http_get_bytes(url, timeout=timeout)
    if raw is None:
        return None
    return raw.decode("utf-8", errors="replace")


def _norm_title(s: str) -> str:
    folded = _fold_accents(s).lower()
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", " ", folded).strip()


def _title_tokens(norm_s: str) -> set[str]:
    if not CJK_RE.search(norm_s):
        return set(norm_s.split())
    tokens: set[str] = set()
    for word in re.findall(r"[a-z0-9]+", norm_s):
        tokens.add(word)
    for run in re.findall(r"[\u4e00-\u9fff]+", norm_s):
        for ch in run:
            tokens.add(ch)
        for i in range(len(run) - 1):
            tokens.add(run[i : i + 2])
    return tokens


def title_similarity(a: str, b: str) -> float:
    na, nb = _norm_title(a), _norm_title(b)
    if not na or not nb:
        return 0.0
    seq = difflib.SequenceMatcher(None, na, nb).ratio()
    ta, tb = _title_tokens(na), _title_tokens(nb)
    jaccard = len(ta & tb) / max(1, len(ta | tb))
    return round(0.6 * seq + 0.4 * jaccard, 4)


def _extract_crossref_meta(msg: dict[str, Any]) -> dict[str, Any]:
    title_list = msg.get("title") or []
    title = _strip_markup(title_list[0]) if title_list else ""
    authors = []
    for a in msg.get("author") or []:
        given = (a.get("given") or "").strip()
        family = (a.get("family") or "").strip()
        org_name = (a.get("name") or "").strip()
        if family and given:
            authors.append(f"{given} {family}")
        elif family:
            authors.append(family)
        elif org_name:
            authors.append(f"{{{org_name}}}")
    venue_list = msg.get("container-title") or []
    venue = _strip_markup(venue_list[0]) if venue_list else ""
    year = ""
    years_seen: list[str] = []
    for date_key in ("published-print", "published-online", "issued"):
        parts = (msg.get(date_key) or {}).get("date-parts") or []
        if parts and parts[0] and parts[0][0]:
            y_str = str(parts[0][0])
            if not year:
                year = y_str
            if y_str not in years_seen:
                years_seen.append(y_str)
    if not year:
        parts = (msg.get("created") or {}).get("date-parts") or []
        if parts and parts[0] and parts[0][0]:
            year = str(parts[0][0])
            years_seen.append(year)
    return {
        "title": title,
        "authors": authors,
        "venue": venue,
        "year": year,
        "years": years_seen,
        "volume": str(msg.get("volume", "")),
        "issue": str(msg.get("issue", "")),
        "pages": str(msg.get("page", "")),
        "doi": _normalize_doi(str(msg.get("DOI", ""))),
        "publisher": str(msg.get("publisher", "")),
    }


def _lookup_crossref_doi(doi: str) -> dict[str, Any] | None:
    norm = _normalize_doi(doi)
    if not norm:
        return None
    url = f"https://api.crossref.org/works/{urllib.parse.quote(norm, safe='')}"
    data = _http_get_json(url)
    if data and data.get("status") == "ok" and isinstance(data.get("message"), dict):
        meta = _extract_crossref_meta(data["message"])
        meta["_source"] = "crossref-doi"
        return meta
    return None


def _lookup_arxiv(arxiv_id: str) -> dict[str, Any] | None:
    norm = _normalize_arxiv_id(arxiv_id)
    if not norm:
        return None
    url = f"https://export.arxiv.org/api/query?id_list={urllib.parse.quote(norm)}"
    xml_txt = _http_get_text(url)
    if not xml_txt:
        return None
    try:
        root = ET.fromstring(xml_txt)
        ns = {"a": "http://www.w3.org/2005/Atom"}
        entry = root.find("a:entry", ns)
        if entry is None:
            return None
        title_el = entry.find("a:title", ns)
        title = re.sub(r"\s+", " ", (title_el.text or "")).strip() if title_el is not None else ""
        if not title or title.lower() == "error":
            return None
        authors = [a.text.strip() for a in entry.findall("a:author/a:name", ns) if a.text]
        pub = entry.find("a:published", ns)
        year = (pub.text or "")[:4] if pub is not None else ""
        base_arxiv_id = re.sub(r"v\d+$", "", norm, flags=re.IGNORECASE)
        return {
            "title": title,
            "authors": authors,
            "venue": f"arXiv preprint arXiv:{norm}",
            "year": year,
            "volume": "",
            "issue": "",
            "pages": "",
            "doi": f"10.48550/arXiv.{base_arxiv_id}",
            "publisher": "arXiv",
            "_source": "arxiv",
        }
    except ET.ParseError as exc:
        _record_http_error(f"Invalid XML from export.arxiv.org: {exc}")
        return None
    except Exception:
        return None


def _lookup_openalex_title(title: str) -> dict[str, Any] | None:
    if not title or len(title) < 6:
        return None
    q = urllib.parse.quote(title)
    url = f"https://api.openalex.org/works?search={q}&per-page=3"
    data = _http_get_json(url)
    if not data or not data.get("results"):
        return None
    best = None
    best_sim = -1.0
    for w in data["results"]:
        cand_title = _strip_markup(w.get("display_name") or w.get("title") or "")
        sim = title_similarity(title, cand_title)
        if sim > best_sim:
            best_sim = sim
            best = w
    if not best:
        return None
    authors = [
        (a.get("author") or {}).get("display_name", "")
        for a in (best.get("authorships") or [])
        if (a.get("author") or {}).get("display_name")
    ]
    loc = best.get("primary_location") or {}
    src = loc.get("source") or {}
    biblio = best.get("biblio") or {}
    fp = str(biblio.get("first_page") or "").strip()
    lp = str(biblio.get("last_page") or "").strip()
    if fp and lp and fp != lp:
        pages = f"{fp}-{lp}"
    else:
        pages = fp or lp
    doi = _normalize_doi(best.get("doi") or "")
    return {
        "title": _strip_markup(best.get("display_name") or best.get("title") or ""),
        "authors": authors,
        "venue": _strip_markup(src.get("display_name") or ""),
        "year": str(best.get("publication_year") or ""),
        "volume": str(biblio.get("volume") or ""),
        "issue": str(biblio.get("issue") or ""),
        "pages": pages,
        "doi": doi,
        "publisher": "",
        "_source": "openalex",
        "_sim": best_sim,
    }


def _lookup_crossref_title(title: str) -> dict[str, Any] | None:
    if not title or len(title) < 6:
        return None
    q = urllib.parse.quote(title)
    url = f"https://api.crossref.org/works?query.title={q}&rows=3"
    data = _http_get_json(url)
    items = (data or {}).get("message", {}).get("items") or []
    if not items:
        return None
    best_meta = None
    best_sim = -1.0
    for item in items:
        meta = _extract_crossref_meta(item)
        sim = title_similarity(title, meta["title"])
        if sim > best_sim:
            best_sim = sim
            best_meta = meta
    if best_meta:
        best_meta["_source"] = "crossref-title"
        best_meta["_sim"] = best_sim
    return best_meta


def verify_reference(ref: Reference, enrich: bool = True) -> Reference:
    meta: dict[str, Any] | None = None
    exact_id = False
    ref.diffs = []
    ref.source_api = ""

    norm_doi = _normalize_doi(ref.doi)
    doi_arxiv = _extract_arxiv_from_doi(norm_doi)
    norm_arxiv = _normalize_arxiv_id(ref.arxiv_id) or doi_arxiv
    doi_hit = False
    doi_not_found = False
    doi_net_err = False
    arxiv_hit = False
    arxiv_not_found = False
    arxiv_net_err = False

    net_errors: list[str] = []
    token = _HTTP_ERRORS.set(net_errors)
    try:
        if norm_doi and not doi_arxiv:
            err_before = len(net_errors)
            try:
                meta = _lookup_crossref_doi(norm_doi)
            except (urllib.error.URLError, TimeoutError, OSError) as exc:
                net_errors.append(str(exc))
                meta = None
            if meta:
                exact_id = True
                doi_hit = True
            else:
                doi_net_err = len(net_errors) > err_before
                if not doi_net_err:
                    doi_not_found = True

        if meta is None and norm_arxiv:
            err_before = len(net_errors)
            try:
                meta = _lookup_arxiv(norm_arxiv)
            except (urllib.error.URLError, TimeoutError, OSError) as exc:
                net_errors.append(str(exc))
                meta = None
            if meta:
                exact_id = True
                arxiv_hit = True
                if doi_arxiv and (
                    re.sub(r"v\d+$", "", doi_arxiv, flags=re.IGNORECASE).lower()
                    == re.sub(r"v\d+$", "", norm_arxiv, flags=re.IGNORECASE).lower()
                ):
                    doi_hit = True
            else:
                arxiv_net_err = len(net_errors) > err_before
                if not arxiv_net_err:
                    arxiv_not_found = True

        if meta is None and ref.title:
            try:
                meta = _lookup_openalex_title(ref.title)
            except (urllib.error.URLError, TimeoutError, OSError) as exc:
                net_errors.append(str(exc))
                meta = None
            if not meta or meta.get("_sim", 0.0) < 0.78:
                try:
                    cr = _lookup_crossref_title(ref.title)
                except (urllib.error.URLError, TimeoutError, OSError) as exc:
                    net_errors.append(str(exc))
                    cr = None
                if cr and cr.get("_sim", 0.0) > (meta.get("_sim", 0.0) if meta else -1.0):
                    meta = cr
    finally:
        _HTTP_ERRORS.reset(token)

    if meta is None:
        ref.confidence = 0.0
        if net_errors:
            ref.status = "UNREACHABLE"
            unique_errs = "; ".join(dict.fromkeys(net_errors))
            ref.diffs.append(f"Verification unreachable due to network/API error: {unique_errs}")
        else:
            ref.status = "HALLUCINATED"
            ref.diffs.append("No matching work found in Crossref, OpenAlex, or arXiv.")
        return ref

    sim = title_similarity(ref.title, meta["title"]) if ref.title else (1.0 if exact_id else 0.0)
    ref.source_api = meta.get("_source", "")
    ref.confidence = 1.0 if (exact_id and sim >= 0.85) else sim

    if not exact_id and sim < 0.62:
        if net_errors:
            ref.status = "UNREACHABLE"
            unique_errs = "; ".join(dict.fromkeys(net_errors))
            ref.diffs = [
                f"Best candidate title similarity low ({sim:.2f}), and API lookup encountered network error: {unique_errs}"
            ]
        else:
            ref.status = "HALLUCINATED"
            ref.diffs = [f"Best candidate title similarity too low ({sim:.2f}): '{meta['title']}'"]
        return ref

    # Compare key fields for partial-hallucination / mismatch detection
    diffs: list[str] = []
    if norm_doi and not doi_hit:
        meta_doi = _normalize_doi(meta.get("doi", ""))
        if meta_doi and norm_doi.lower() != meta_doi.lower():
            diffs.append(f"DOI mismatch: input='{norm_doi}' vs official='{meta_doi}'")
        elif doi_not_found:
            diffs.append(f"Input DOI '{norm_doi}' not found on Crossref")
        elif doi_net_err and not meta_doi:
            diffs.append(f"Input DOI '{norm_doi}' could not be verified on Crossref")

    if norm_arxiv and not arxiv_hit and (arxiv_not_found or arxiv_net_err):
        if arxiv_not_found:
            diffs.append(f"Input arXiv ID '{norm_arxiv}' not found on arXiv")
        else:
            diffs.append(f"Input arXiv ID '{norm_arxiv}' could not be verified on arXiv")

    if ref.title and sim < 0.85:
        diffs.append(f"Title mismatch (sim={sim:.2f}): input='{ref.title}' vs official='{meta['title']}'")
    valid_years = {str(y) for y in (meta.get("years") or []) if y}
    if meta.get("year"):
        valid_years.add(str(meta["year"]))
    if ref.year and valid_years and str(ref.year) not in valid_years:
        diffs.append(f"Year mismatch: input={ref.year} vs official={meta['year']}")
    if ref.authors and meta.get("authors"):
        in_authors = [(a, _norm_surname(a)) for a in ref.authors if _norm_surname(a)]
        off_surnames = {_norm_surname(a) for a in meta["authors"] if _norm_surname(a)}
        if in_authors and off_surnames:
            first_raw, first_in = in_authors[0]
            if first_in not in off_surnames:
                diffs.append(
                    f"First author mismatch: input='{_display_author(first_raw)}' vs official='{_display_author(meta['authors'][0])}'"
                )

    if diffs:
        ref.status = "MISMATCH"
        ref.diffs = diffs
    else:
        ref.status = "VERIFIED"

    # Enrich missing fields ONLY for VERIFIED references (never silently mutate MISMATCH)
    if enrich and ref.status == "VERIFIED":
        if not ref.title and meta.get("title"):
            ref.title = meta["title"]
        if not ref.authors and meta.get("authors"):
            ref.authors = meta["authors"]
        if not ref.venue and meta.get("venue"):
            ref.venue = meta["venue"]
        if not ref.year and meta.get("year"):
            ref.year = meta["year"]
        if not ref.volume and meta.get("volume"):
            ref.volume = meta["volume"]
        if not ref.issue and meta.get("issue"):
            ref.issue = meta["issue"]
        if not ref.pages and meta.get("pages"):
            ref.pages = meta["pages"]
        if not ref.doi and meta.get("doi"):
            ref.doi = _normalize_doi(meta["doi"])
        if not ref.arxiv_id and doi_arxiv:
            ref.arxiv_id = doi_arxiv

    return ref


# ---------------------------------------------------------------------------
# Offline Format & Consistency Linter
# ---------------------------------------------------------------------------


def lint_references(refs: list[Reference], doi_required: bool = False) -> None:
    seen_dois: dict[str, int] = {}
    seen_titles: dict[str, int] = {}

    for r in refs:
        r.lint_warnings = []
        if not r.title:
            r.lint_warnings.append("Missing title")
        if not r.authors:
            r.lint_warnings.append("Missing authors")
        if not r.year:
            r.lint_warnings.append("Missing publication year")
        if not r.venue and r.entry_type in ("article", "inproceedings"):
            r.lint_warnings.append("Missing journal/conference venue")
        if doi_required and not r.doi:
            r.lint_warnings.append("Missing DOI (required by target journal)")
        punct_source = r.raw_text or " ".join([r.title, r.venue, " ".join(r.authors)])
        if punct_source and re.search(r"[，。；：（）]", punct_source):
            if CJK_RE.search(punct_source):
                r.lint_warnings.append(
                    "Full-width Chinese punctuation detected (GB/T 7714-2015 requires half-width punctuation)"
                )
            else:
                r.lint_warnings.append("Full-width Chinese punctuation detected inside English reference")

        norm_doi = _normalize_doi(r.doi)
        if norm_doi:
            d_key = norm_doi.lower()
            if d_key in seen_dois:
                r.lint_warnings.append(f"Duplicate DOI with entry [{seen_dois[d_key]}]")
            else:
                seen_dois[d_key] = r.index
        nt = _norm_title(r.title)
        min_title_len = 4 if CJK_RE.search(nt) else 13
        if nt and len(nt) >= min_title_len:
            if nt in seen_titles:
                r.lint_warnings.append(f"Duplicate title with entry [{seen_titles[nt]}]")
            else:
                seen_titles[nt] = r.index


# ---------------------------------------------------------------------------
# Citation Formatters: GB/T 7714-2015, IEEE, AIAA, Elsevier, Harvard/APA, BibTeX
# ---------------------------------------------------------------------------


def _is_chinese_ref(ref: Reference) -> bool:
    return bool(CJK_RE.search(ref.title + " " + ref.venue + " " + " ".join(ref.authors)))


def _format_author_initials(name: str, surname_first: bool = False) -> str:
    s = (name or "").strip()
    if not s:
        return ""
    if _is_protected_author(s):
        return _unwrap_protected_author(s)
    if CJK_RE.search(s):
        return s
    surname, given = _parse_author_name(s)
    if not surname:
        return ""
    init_letters = _extract_initials(given)
    if surname_first:
        # GB/T 7714 style: SURNAME G N (uppercase surname, initials without dots)
        init_nodot = " ".join(init_letters)
        return f"{surname.upper()} {init_nodot}".strip()
    initials = [ch + "." for ch in init_letters]
    return f"{' '.join(initials)} {surname}".strip()


def _format_author_surname_initials(name: str) -> str:
    s = (name or "").strip()
    if not s:
        return ""
    if _is_protected_author(s):
        return _unwrap_protected_author(s)
    if CJK_RE.search(s):
        return s
    surname, given = _parse_author_name(s)
    if not surname:
        return ""
    init_letters = _extract_initials(given)
    if not init_letters:
        return surname
    initials = " ".join(ch + "." for ch in init_letters)
    return f"{surname}, {initials}"


def _gbt_type_code(entry_type: str, has_url: bool = False) -> str:
    return {
        "article": "[J]",
        "inproceedings": "[C]",
        "book": "[M]",
        "phdthesis": "[D]",
        "mastersthesis": "[D]",
        "techreport": "[R]",
        "misc": "[EB/OL]" if has_url else "[J]",
    }.get(entry_type, "[J]")


def format_gbt7714(ref: Reference, include_doi: bool = False) -> str:
    is_cn = _is_chinese_ref(ref)
    default_author = "佚名" if is_cn else "Anonymous"
    raw_authors = [a.strip() for a in ref.authors if a and a.strip()]
    if raw_authors:
        formatted = [
            _unwrap_protected_author(a)
            if _is_protected_author(a)
            else (a if CJK_RE.search(a) else _format_author_initials(a, surname_first=True))
            for a in raw_authors[:3]
        ]
        formatted = [a for a in formatted if a]
        author_str = ", ".join(formatted) if formatted else default_author
        if len(raw_authors) > 3:
            author_str += ", 等" if is_cn else ", et al"
    else:
        author_str = default_author

    tcode = _gbt_type_code(ref.entry_type, has_url=bool(ref.url or ref.arxiv_id))
    parts: list[str] = []

    pub_source = ref.venue
    if tcode == "[M]" and ref.publisher:
        if pub_source and ref.publisher.lower() not in pub_source.lower():
            pub_source = f"{pub_source}: {ref.publisher}"
        elif not pub_source:
            pub_source = ref.publisher

    if pub_source:
        tail = pub_source
        if ref.year:
            tail += f", {ref.year}"
            if ref.volume:
                tail += f", {ref.volume}"
                if ref.issue:
                    tail += f"({ref.issue})"
            elif ref.issue:
                tail += f"({ref.issue})"
        else:
            if ref.volume:
                tail += f", {ref.volume}"
                if ref.issue:
                    tail += f"({ref.issue})"
            elif ref.issue:
                tail += f", ({ref.issue})"
        if ref.pages:
            tail += f": {ref.pages}"
        if tcode == "[C]":
            parts.append(f"[{ref.index}] {author_str}. {ref.title}{tcode}//{tail}.")
        else:
            parts.append(f"[{ref.index}] {author_str}. {ref.title}{tcode}.")
            parts.append(tail + ".")
    else:
        parts.append(f"[{ref.index}] {author_str}. {ref.title}{tcode}.")
        if ref.year:
            tail = ref.year
            if ref.issue and not ref.volume:
                tail += f"({ref.issue})"
            if ref.pages:
                tail += f": {ref.pages}"
            parts.append(f"{tail}.")

    if tcode == "[EB/OL]":
        eb_url = (ref.url or "").strip()
        if not eb_url and ref.arxiv_id:
            eb_url = f"https://arxiv.org/abs/{_normalize_arxiv_id(ref.arxiv_id)}"
        if eb_url:
            parts.append(eb_url)

    norm_doi = _normalize_doi(ref.doi)
    if include_doi and norm_doi:
        parts.append(f"DOI: {norm_doi}.")
    return " ".join(parts)


def format_ieee(ref: Reference, include_doi: bool = False) -> str:
    authors = [a for a in (_format_author_initials(x, surname_first=False) for x in ref.authors) if a]
    if len(authors) > 6:
        author_str = f"{authors[0]} et al."
    elif len(authors) == 2:
        author_str = f"{authors[0]} and {authors[1]}"
    elif len(authors) > 2:
        author_str = ", ".join(authors[:-1]) + f", and {authors[-1]}"
    elif authors:
        author_str = authors[0]
    else:
        author_str = "Anonymous"

    tail_items: list[str] = []
    if ref.venue:
        if ref.entry_type == "inproceedings" and not re.match(r"^in\s+", ref.venue, re.IGNORECASE):
            tail_items.append(f"in {ref.venue}")
        else:
            tail_items.append(ref.venue)
    if ref.volume:
        tail_items.append(f"vol. {ref.volume}")
    if ref.issue:
        tail_items.append(f"no. {ref.issue}")
    if ref.pages:
        tail_items.append(f"pp. {ref.pages}")
    if ref.year:
        tail_items.append(ref.year)

    if tail_items:
        out = f'[{ref.index}] {author_str}, "{ref.title}," ' + ", ".join(tail_items) + "."
    else:
        out = f'[{ref.index}] {author_str}, "{ref.title}."'

    norm_doi = _normalize_doi(ref.doi)
    if include_doi and norm_doi:
        out += f" doi: {norm_doi}."
    return out


def format_elsevier_num(ref: Reference, include_doi: bool = False) -> str:
    authors = [a for a in (_format_author_initials(x, surname_first=False) for x in ref.authors) if a]
    if len(authors) > 6:
        author_str = ", ".join(authors[:6]) + ", et al."
    elif authors:
        author_str = ", ".join(authors)
    else:
        author_str = "Anonymous"

    bib_parts: list[str] = []
    if ref.venue:
        bib_parts.append(ref.venue)
    if ref.volume:
        bib_parts.append(ref.volume)
    if ref.issue:
        bib_parts.append(f"({ref.issue})")
    if ref.year:
        bib_parts.append(f"({ref.year})")
    if ref.pages:
        bib_parts.append(ref.pages)

    if bib_parts:
        out = f"[{ref.index}] {author_str}, {ref.title}, {' '.join(bib_parts)}."
    else:
        out = f"[{ref.index}] {author_str}, {ref.title}."
    norm_doi = _normalize_doi(ref.doi)
    if include_doi and norm_doi:
        out += f" https://doi.org/{norm_doi}"
    return out


def format_aiaa(ref: Reference) -> str:
    authors = [a for a in (_format_author_initials(x, surname_first=False) for x in ref.authors) if a]
    author_str = ", ".join(authors[:-1]) + f", and {authors[-1]}" if len(authors) > 1 else (authors[0] if authors else "Anonymous")
    tail_items: list[str] = []
    if ref.venue:
        tail_items.append(ref.venue)
    if ref.volume:
        tail_items.append(f"Vol. {ref.volume}")
    if ref.issue:
        tail_items.append(f"No. {ref.issue}")
    if ref.year:
        tail_items.append(ref.year)
    if ref.pages:
        tail_items.append(f"pp. {ref.pages}")

    if tail_items:
        out = f'[{ref.index}] {author_str}, "{ref.title}," ' + ", ".join(tail_items) + "."
    else:
        out = f'[{ref.index}] {author_str}, "{ref.title}."'

    norm_doi = _normalize_doi(ref.doi)
    if norm_doi:
        out += f" https://doi.org/{norm_doi}"
    return out


def format_harvard_apa(ref: Reference, include_doi: bool = False, style: str = "harvard") -> str:
    formatted = [a for a in (_format_author_surname_initials(x) for x in ref.authors) if a]
    if not formatted:
        author_str = "Anonymous"
    elif len(formatted) == 1:
        author_str = formatted[0]
    elif len(formatted) > 6:
        author_str = ", ".join(formatted[:6]) + ", et al."
    elif len(formatted) == 2:
        if style == "apa":
            author_str = f"{formatted[0]}, & {formatted[1]}"
        else:
            author_str = f"{formatted[0]} and {formatted[1]}"
    else:
        if style == "apa":
            author_str = ", ".join(formatted[:-1]) + f", & {formatted[-1]}"
        else:
            author_str = ", ".join(formatted[:-1]) + f" and {formatted[-1]}"

    year_str = f"({ref.year})" if ref.year else "(n.d.)"
    segs = [f"{author_str} {year_str}. {ref.title}."]
    if ref.venue:
        v = ref.venue
        if ref.volume:
            v += f", {ref.volume}"
            if ref.issue:
                v += f"({ref.issue})"
        elif ref.issue:
            v += f", ({ref.issue})"
        if ref.pages:
            v += f", {ref.pages}"
        segs.append(v + ".")
    norm_doi = _normalize_doi(ref.doi)
    if include_doi and norm_doi:
        segs.append(f"https://doi.org/{norm_doi}")
    return " ".join(segs)


def _escape_bibtex_text(s: str) -> str:
    return re.sub(r"(?<!\\)([%&_#$])", r"\\\1", s or "")


def _format_bibtex_author(author: str) -> str:
    if _is_protected_author(author):
        inner = _escape_bibtex_text(_unwrap_protected_author(author))
        return f"{{{inner}}}"
    return _escape_bibtex_text(author.strip())


def _format_bibtex_pages(pages: str) -> str:
    s = (pages or "").strip()
    if not s:
        return ""
    return re.sub(r"(?<=[0-9A-Za-z])\s*(?:--|[-–—])\s*(?=[0-9A-Za-z])", "--", s)


def format_bibtex_list(refs: list[Reference]) -> str:
    used_keys: set[str] = set()
    blocks: list[str] = []
    venue_field_map = {
        "inproceedings": "booktitle",
        "incollection": "booktitle",
        "proceedings": "booktitle",
        "phdthesis": "school",
        "mastersthesis": "school",
        "techreport": "institution",
        "misc": "howpublished",
    }
    for r in refs:
        key = r.citekey
        if not key:
            surname, _ = _parse_author_name(r.authors[0]) if r.authors else ("", "")
            first_author = re.sub(r"[^a-z0-9]", "", _fold_accents(surname).lower()) or "ref"
            first_word = re.sub(r"[^a-z0-9]", "", _fold_accents(r.title.split()[0] if r.title else "work").lower()) or "work"
            key = f"{first_author}{r.year or 'nd'}{first_word}"
        base_key = key
        suffix = 2
        while key in used_keys:
            key = f"{base_key}_{suffix}"
            suffix += 1
        used_keys.add(key)

        lines = [f"@{r.entry_type}{{{key},"]
        if r.authors:
            formatted_authors = [_format_bibtex_author(a) for a in r.authors if a and a.strip()]
            if formatted_authors:
                lines.append(f"  author = {{{' and '.join(formatted_authors)}}},")
        if r.title:
            lines.append(f"  title = {{{_escape_bibtex_text(r.title)}}},")
        if r.venue:
            v_field = venue_field_map.get(r.entry_type, "journal")
            lines.append(f"  {v_field} = {{{_escape_bibtex_text(r.venue)}}},")
        if r.publisher:
            lines.append(f"  publisher = {{{_escape_bibtex_text(r.publisher)}}},")
        if r.year:
            lines.append(f"  year = {{{_escape_bibtex_text(r.year)}}},")
        if r.volume:
            lines.append(f"  volume = {{{_escape_bibtex_text(r.volume)}}},")
        if r.issue:
            lines.append(f"  number = {{{_escape_bibtex_text(r.issue)}}},")
        if r.pages:
            lines.append(f"  pages = {{{_format_bibtex_pages(r.pages)}}},")
        if r.doi:
            lines.append(f"  doi = {{{_normalize_doi(r.doi)}}},")
        if r.arxiv_id:
            norm_arxiv = _normalize_arxiv_id(r.arxiv_id)
            if norm_arxiv:
                lines.append(f"  eprint = {{{norm_arxiv}}},")
                lines.append("  archivePrefix = {arXiv},")
        if r.url:
            lines.append(f"  url = {{{r.url.strip()}}},")
        lines.append("}")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks) + "\n"


def _author_sort_key(r: Reference) -> tuple[str, str, str]:
    if r.authors:
        surname, given = _parse_author_name(r.authors[0])
        if surname:
            return (_fold_accents(surname).lower(), _fold_accents(given).lower(), r.year)
    return (_fold_accents(r.title).lower(), "", r.year)


def format_references(
    refs: list[Reference],
    style: str,
    doi_required: bool = False,
    include_doi: bool | None = None,
) -> list[str]:
    show_doi = doi_required if include_doi is None else include_doi
    if style in ("harvard", "apa"):
        ordered = sorted(refs, key=_author_sort_key)
        return [format_harvard_apa(r, include_doi=show_doi, style=style) for r in ordered]
    out: list[str] = []
    for i, r in enumerate(refs, 1):
        r.index = i
        if style == "gbt7714":
            out.append(format_gbt7714(r, include_doi=show_doi))
        elif style == "aiaa":
            out.append(format_aiaa(r))
        elif style == "elsevier-num":
            out.append(format_elsevier_num(r, include_doi=show_doi))
        elif style == "ieee":
            out.append(format_ieee(r, include_doi=show_doi))
        else:
            out.append(format_ieee(r, include_doi=show_doi))
    return out


# ---------------------------------------------------------------------------
# Native Word .docx Exporter (Hanging Indent + Times New Roman + 宋体)
# ---------------------------------------------------------------------------


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _sanitize_xml_text(text: str) -> str:
    return _XML_CTRL_RE.sub("", text or "")


CONTENT_TYPES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""

RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""


def write_references_docx(lines: list[str], out_path: Path, font_size_pt: float = 10.5, heading: str = "参考文献") -> None:
    doc = ET.Element(_w("document"))
    body = ET.SubElement(doc, _w("body"))

    def add_para(text: str, sz_pt: float, bold: bool = False, hanging: bool = False, align: str = "both") -> None:
        p = ET.SubElement(body, _w("p"))
        ppr = ET.SubElement(p, _w("pPr"))
        # ECMA-376 CT_PPr order: w:spacing -> w:ind -> w:jc
        sp = ET.SubElement(ppr, _w("spacing"))
        sp.set(_w("before"), "120" if bold else "0")
        sp.set(_w("after"), "120" if bold else "40")
        sp.set(_w("line"), "260")
        sp.set(_w("lineRule"), "auto")
        if hanging:
            ind = ET.SubElement(ppr, _w("ind"))
            ind.set(_w("left"), "420")
            ind.set(_w("hanging"), "420")
        ET.SubElement(ppr, _w("jc")).set(_w("val"), align)

        r = ET.SubElement(p, _w("r"))
        rpr = ET.SubElement(r, _w("rPr"))
        # ECMA-376 CT_RPr order: w:rFonts -> w:b -> w:bCs -> w:sz -> w:szCs
        rf = ET.SubElement(rpr, _w("rFonts"))
        rf.set(_w("ascii"), "Times New Roman")
        rf.set(_w("hAnsi"), "Times New Roman")
        rf.set(_w("cs"), "Times New Roman")
        rf.set(_w("eastAsia"), "宋体")
        if bold:
            ET.SubElement(rpr, _w("b"))
            ET.SubElement(rpr, _w("bCs"))
        sz = str(int(round(sz_pt * 2)))
        ET.SubElement(rpr, _w("sz")).set(_w("val"), sz)
        ET.SubElement(rpr, _w("szCs")).set(_w("val"), sz)
        t = ET.SubElement(r, _w("t"))
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = _sanitize_xml_text(text)

    if heading:
        add_para(heading, sz_pt=14.0, bold=True, hanging=False, align="center")
    for ln in lines:
        add_para(ln, sz_pt=font_size_pt, bold=False, hanging=True, align="both")

    sect_pr = ET.SubElement(body, _w("sectPr"))
    pg_sz = ET.SubElement(sect_pr, _w("pgSz"))
    pg_sz.set(_w("w"), "11906")
    pg_sz.set(_w("h"), "16838")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("word/document.xml", ET.tostring(doc, encoding="utf-8", xml_declaration=True))


def _escape_md_cell(text: str) -> str:
    return (text or "").replace("|", r"\|").replace("\r\n", " ").replace("\n", " ").replace("\r", " ")


def render_audit_markdown(refs: list[Reference], style: str, journal_id: str = "") -> str:
    counts = {"VERIFIED": 0, "MISMATCH": 0, "HALLUCINATED": 0, "UNREACHABLE": 0, "UNCHECKED": 0}
    for r in refs:
        counts[r.status] = counts.get(r.status, 0) + 1

    lines = [
        "# cite-guard 参考文献真伪与格式审计报告",
        "",
        f"- **总条目数**: {len(refs)} | **目标格式**: `{style}`" + (f" (`--journal {journal_id}`)" if journal_id else ""),
        (
            f"- **核验统计**: 🟢 已验证 `{counts['VERIFIED']}` | 🟡 字段冲突 `{counts['MISMATCH']}`"
            f" | 🔴 疑似幻觉/查无此文 `{counts['HALLUCINATED']}` | 🟠 网络不可达 `{counts['UNREACHABLE']}`"
            f" | ⚪ 离线未核验 `{counts['UNCHECKED']}`"
        ),
        "",
        "| # | 状态 | 置信度 | 标题 / 核验来源 | 差异与格式告警 |",
        "| :---: | :---: | :---: | :--- | :--- |",
    ]
    badge = {
        "VERIFIED": "🟢 VERIFIED",
        "MISMATCH": "🟡 MISMATCH",
        "HALLUCINATED": "🔴 HALLUCINATED",
        "UNREACHABLE": "🟠 UNREACHABLE",
        "UNCHECKED": "⚪ UNCHECKED",
    }
    for r in refs:
        issues = "; ".join(r.diffs + r.lint_warnings) or "—"
        src = f" ({r.source_api})" if r.source_api else ""
        title_cell = _escape_md_cell(f"{r.title or r.raw_text[:40]}{src}")
        issues_cell = _escape_md_cell(issues)
        lines.append(f"| {r.index} | {badge.get(r.status, r.status)} | {r.confidence:.2f} | {title_cell} | {issues_cell} |")
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------------------
# CLI Entry Point
# ---------------------------------------------------------------------------


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="cite-guard: Verify academic references against Crossref/OpenAlex/arXiv and format to GB/T 7714, IEEE, AIAA, BibTeX, or Word .docx."
    )
    parser.add_argument("--file", type=Path, help="Input file (.bib, .txt, .md, .docx, .json); reads stdin if omitted")
    parser.add_argument("--offline", action="store_true", help="Skip online Crossref/OpenAlex/arXiv verification (lint & format only)")
    parser.add_argument("--no-enrich", action="store_true", help="Do not auto-fill missing metadata fields during verification")
    parser.add_argument("--journal", help="Target journal preset ID/alias from journal-presets (e.g. hkxb-cn, ieee-tro, aiaa-jgcd, automatica)")
    parser.add_argument("--style", choices=["gbt7714", "ieee", "aiaa", "elsevier-num", "harvard", "apa", "bibtex"], help="Citation output style")
    parser.add_argument("--doi", action="store_true", help="Include DOI in formatted references")
    parser.add_argument("--docx", type=Path, help="Export formatted references to a native Word .docx file")
    parser.add_argument("--bib-out", type=Path, help="Export cleaned & enriched BibTeX file")
    parser.add_argument("--report", type=Path, help="Save Markdown audit report to file")
    parser.add_argument("--json", action="store_true", dest="as_json", help="Print full structured JSON audit result")
    args = parser.parse_args(argv)

    try:
        raw_text = None
        if not args.file:
            if hasattr(sys.stdin, "isatty") and sys.stdin.isatty():
                print(
                    "[ERROR] No input provided. Pass --file <path> (e.g. refs.bib, refs.txt, paper.docx) "
                    "or pipe references via stdin (e.g. cat refs.bib | python3 scripts/cite_guard.py).",
                    file=sys.stderr,
                )
                return 1
            raw_text = sys.stdin.read()
            if not raw_text.strip():
                print("[ERROR] Empty input. Provide --file or pipe references via stdin.", file=sys.stderr)
                return 1

        refs = load_references(args.file, raw_text=raw_text)
        if not refs:
            print("[ERROR] No references parsed from input.", file=sys.stderr)
            return 1

        style = args.style or "gbt7714"
        doi_required = False
        journal_id = ""
        if args.journal:
            jp = resolve_journal_citation_preset(args.journal)
            journal_id = jp["id"]
            if not args.style:
                style = jp["style"]
            doi_required = bool(jp.get("doi_required"))
        include_doi = bool(args.doi or doi_required)

        if not args.offline:
            for r in refs:
                verify_reference(r, enrich=not args.no_enrich)

        lint_references(refs, doi_required=doi_required)
        formatted_lines = format_references(refs, style=style, include_doi=include_doi) if style != "bibtex" else []
        bib_text = format_bibtex_list(refs)

        if args.docx:
            heading = "参考文献" if style == "gbt7714" else "References"
            out_lines = formatted_lines if formatted_lines else format_references(refs, style="gbt7714", include_doi=include_doi)
            write_references_docx(out_lines, args.docx, heading=heading)
        if args.bib_out:
            args.bib_out.parent.mkdir(parents=True, exist_ok=True)
            args.bib_out.write_text(bib_text, encoding="utf-8")
        if args.report:
            args.report.parent.mkdir(parents=True, exist_ok=True)
            args.report.write_text(render_audit_markdown(refs, style=style, journal_id=journal_id), encoding="utf-8")
    except (KeyError, ValueError, FileNotFoundError, json.JSONDecodeError, zipfile.BadZipFile) as exc:
        msg = exc.args[0] if isinstance(exc, KeyError) and exc.args else str(exc)
        print(f"[ERROR] {msg}", file=sys.stderr)
        return 1

    hallucinated = sum(1 for r in refs if r.status == "HALLUCINATED")
    mismatched = sum(1 for r in refs if r.status == "MISMATCH")
    unreachable = sum(1 for r in refs if r.status == "UNREACHABLE")

    if args.as_json:
        payload: dict[str, Any] = {
            "summary": {
                "total": len(refs),
                "verified": sum(1 for r in refs if r.status == "VERIFIED"),
                "mismatch": mismatched,
                "hallucinated": hallucinated,
                "unreachable": unreachable,
                "unchecked": sum(1 for r in refs if r.status == "UNCHECKED"),
                "style": style,
                "journal": journal_id,
            },
            "formatted": formatted_lines,
            "references": [asdict(r) for r in refs],
        }
        if style == "bibtex":
            payload["bib_text"] = bib_text
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(render_audit_markdown(refs, style=style, journal_id=journal_id))
        print("## 格式化输出\n")
        if style == "bibtex":
            print(bib_text)
        else:
            for ln in formatted_lines:
                print(ln)

    return 2 if hallucinated > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
