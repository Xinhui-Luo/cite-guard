#!/usr/bin/env python3
"""Unit tests for cite-guard parser, linter, journal-presets integration, formatters, and docx export."""

from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import unittest
import urllib.error
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import cite_guard


class TestCiteGuard(unittest.TestCase):
    def test_bibtex_parse_and_gbt7714_format(self) -> None:
        bib = r"""
@article{kalman1960new,
  author = {Rudolf Emil Kalman},
  title = {A New Approach to Linear Filtering and Prediction Problems},
  journal = {Journal of Basic Engineering},
  year = {1960},
  volume = {82},
  number = {1},
  pages = {35--45},
  doi = {10.1115/1.3662552}
}
@article{zhang2024uav,
  author = {张三 and 李四 and 王五 and 赵六},
  title = {面向复杂扰动的无人机鲁棒轨迹跟踪控制},
  journal = {航空学报},
  year = {2024},
  volume = {45},
  number = {3},
  pages = {120--132}
}
"""
        refs = cite_guard.parse_bibtex(bib)
        self.assertEqual(len(refs), 2)
        formatted = cite_guard.format_references(refs, style="gbt7714", doi_required=False)
        self.assertIn("KALMAN R E", formatted[0])
        self.assertIn("[J]", formatted[0])
        self.assertIn("82(1): 35-45", formatted[0])
        # Chinese ref > 3 authors must truncate to 3 + 等
        self.assertIn("张三, 李四, 王五, 等", formatted[1])
        self.assertNotIn("赵六", formatted[1])

    def test_ieee_aiaa_harvard_and_journal_presets(self) -> None:
        ref = cite_guard.Reference(
            index=1,
            entry_type="article",
            authors=["John Smith", "Alice Doe"],
            title="Model Predictive Control for Quadrotors",
            venue="IEEE Transactions on Robotics",
            year="2023",
            volume="39",
            issue="2",
            pages="100-115",
            doi="10.1109/TRO.2023.000001",
        )
        ieee_str = cite_guard.format_ieee(ref)
        self.assertIn("J. Smith and A. Doe", ieee_str)
        self.assertIn("vol. 39, no. 2, pp. 100-115, 2023.", ieee_str)

        aiaa_str = cite_guard.format_aiaa(ref)
        self.assertIn("Vol. 39, No. 2, 2023, pp. 100-115.", aiaa_str)
        self.assertIn("https://doi.org/10.1109/TRO.2023.000001", aiaa_str)

        # Verify integration with sibling journal-presets repo
        jp_tro = cite_guard.resolve_journal_citation_preset("ieee-tro")
        self.assertEqual(jp_tro["style"], "ieee")
        jp_jgcd = cite_guard.resolve_journal_citation_preset("aiaa-jgcd")
        self.assertEqual(jp_jgcd["style"], "aiaa")
        self.assertTrue(jp_jgcd["doi_required"])
        jp_aut = cite_guard.resolve_journal_citation_preset("automatica")
        self.assertEqual(jp_aut["style"], "harvard")
        jp_hkxb = cite_guard.resolve_journal_citation_preset("hkxb-cn")
        self.assertEqual(jp_hkxb["style"], "gbt7714")

    def test_linter_catches_duplicates_and_punctuation(self) -> None:
        text = """
[1] J. Smith， "Robust Control of Drones，" IEEE TAC， 2022. doi: 10.1109/TAC.2022.123456
[2] J. Smith, "Robust Control of Drones," IEEE TAC, 2022. doi: 10.1109/TAC.2022.123456
"""
        refs = cite_guard.parse_plain_text(text)
        cite_guard.lint_references(refs, doi_required=True)
        self.assertTrue(any("Full-width Chinese punctuation" in w for w in refs[0].lint_warnings))
        self.assertTrue(any("Duplicate DOI" in w for w in refs[1].lint_warnings))

    def test_verify_traffic_light_mocked(self) -> None:
        real_meta = {
            "title": "A New Approach to Linear Filtering and Prediction Problems",
            "authors": ["R. E. Kalman"],
            "venue": "Journal of Basic Engineering",
            "year": "1960",
            "volume": "82",
            "issue": "1",
            "pages": "35-45",
            "doi": "10.1115/1.3662552",
            "_source": "crossref-doi",
        }
        r_ok = cite_guard.Reference(index=1, title=real_meta["title"], year="1960", doi=real_meta["doi"])
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=real_meta):
            cite_guard.verify_reference(r_ok)
        self.assertEqual(r_ok.status, "VERIFIED")
        self.assertEqual(r_ok.volume, "82")

        r_bad_year = cite_guard.Reference(index=2, title=real_meta["title"], year="2025", doi=real_meta["doi"])
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=real_meta):
            cite_guard.verify_reference(r_bad_year)
        self.assertEqual(r_bad_year.status, "MISMATCH")
        self.assertTrue(any("Year mismatch" in d for d in r_bad_year.diffs))

        r_fake = cite_guard.Reference(index=3, title="Quantum Hyper-Warp Anti-Gravity Drone Control 9999")
        with mock.patch.object(cite_guard, "_lookup_openalex_title", return_value=None), mock.patch.object(
            cite_guard, "_lookup_crossref_title", return_value=None
        ):
            cite_guard.verify_reference(r_fake)
        self.assertEqual(r_fake.status, "HALLUCINATED")

    def test_docx_export_and_roundtrip_parse(self) -> None:
        lines = [
            "[1] KALMAN R E. A New Approach to Linear Filtering and Prediction Problems[J]. Journal of Basic Engineering, 1960, 82(1): 35-45.",
            "[2] 张三, 李四. 无人机鲁棒轨迹跟踪控制[J]. 航空学报, 2024, 45(3): 120-132.",
        ]
        with tempfile.TemporaryDirectory() as tmp:
            out_docx = Path(tmp) / "refs.docx"
            cite_guard.write_references_docx(lines, out_docx, heading="参考文献")
            self.assertTrue(out_docx.is_file())
            with zipfile.ZipFile(out_docx, "r") as zf:
                xml_str = zf.read("word/document.xml").decode("utf-8")
            self.assertIn("Times New Roman", xml_str)
            self.assertIn("宋体", xml_str)
            self.assertIn('w:hanging="420"', xml_str)

            # Parse back from .docx!
            parsed = cite_guard.parse_docx_references(out_docx)
            self.assertEqual(len(parsed), 2)
            self.assertEqual(parsed[0].year, "1960")
            self.assertEqual(parsed[1].year, "2024")

    # ------------------------------------------------------------------
    # Batch 1 P0 Regression Tests
    # ------------------------------------------------------------------

    def test_p0_1_fake_doi_and_arxiv_verification_and_normalization(self) -> None:
        # DOI & arXiv prefix normalization
        self.assertEqual(cite_guard._normalize_doi("https://doi.org/10.1115/1.3662552"), "10.1115/1.3662552")
        self.assertEqual(cite_guard._normalize_doi("http://dx.doi.org/10.1115/1.3662552"), "10.1115/1.3662552")
        self.assertEqual(cite_guard._normalize_doi("HTTPS://DX.DOI.ORG/10.1115/1.3662552"), "10.1115/1.3662552")
        self.assertEqual(cite_guard._normalize_doi("DOI: 10.1115/1.3662552."), "10.1115/1.3662552")
        self.assertEqual(cite_guard._normalize_arxiv_id("arXiv:1706.03762v5"), "1706.03762v5")
        self.assertEqual(cite_guard._normalize_arxiv_id("ARXIV: 2401.12345"), "2401.12345")

        real_meta = {
            "title": "A New Approach to Linear Filtering and Prediction Problems",
            "authors": ["R. E. Kalman"],
            "venue": "Journal of Basic Engineering",
            "year": "1960",
            "volume": "82",
            "issue": "1",
            "pages": "35-45",
            "doi": "10.1115/1.3662552",
            "_source": "openalex",
            "_sim": 1.0,
        }

        # Valid DOI with https://doi.org/ prefix resolves via normalized DOI
        r_prefixed = cite_guard.Reference(
            index=1,
            title=real_meta["title"],
            authors=["R. E. Kalman"],
            year="1960",
            doi="https://doi.org/10.1115/1.3662552",
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value={**real_meta, "_source": "crossref-doi"}) as m_doi:
            cite_guard.verify_reference(r_prefixed)
        m_doi.assert_called_once_with("10.1115/1.3662552")
        self.assertEqual(r_prefixed.status, "VERIFIED")

        # Fake DOI + real title -> falls back to title search -> MUST be MISMATCH (never VERIFIED)
        r_fake_doi = cite_guard.Reference(
            index=2,
            title=real_meta["title"],
            authors=["R. E. Kalman"],
            year="1960",
            doi="https://doi.org/10.1115/9.9999999",
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=None), mock.patch.object(
            cite_guard, "_lookup_openalex_title", return_value=real_meta
        ):
            cite_guard.verify_reference(r_fake_doi)
        self.assertEqual(r_fake_doi.status, "MISMATCH")
        self.assertTrue(any("DOI" in d for d in r_fake_doi.diffs))

        # Fake DOI + real title where fallback metadata has no DOI -> still MISMATCH with Crossref note
        meta_no_doi = {**real_meta, "doi": ""}
        r_fake_doi_no_meta_doi = cite_guard.Reference(
            index=3,
            title=real_meta["title"],
            authors=["R. E. Kalman"],
            year="1960",
            doi="10.9999/fabricated.doi",
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=None), mock.patch.object(
            cite_guard, "_lookup_openalex_title", return_value=meta_no_doi
        ):
            cite_guard.verify_reference(r_fake_doi_no_meta_doi)
        self.assertEqual(r_fake_doi_no_meta_doi.status, "MISMATCH")
        self.assertTrue(any("not found on Crossref" in d for d in r_fake_doi_no_meta_doi.diffs))

        # Fake arXiv ID + real title -> falls back to title search -> MUST be MISMATCH (never VERIFIED)
        r_fake_arxiv = cite_guard.Reference(
            index=4,
            title=real_meta["title"],
            authors=["R. E. Kalman"],
            year="1960",
            arxiv_id="arXiv:2401.99999",
        )
        with mock.patch.object(cite_guard, "_lookup_arxiv", return_value=None), mock.patch.object(
            cite_guard, "_lookup_openalex_title", return_value=real_meta
        ):
            cite_guard.verify_reference(r_fake_arxiv)
        self.assertEqual(r_fake_arxiv.status, "MISMATCH")
        self.assertTrue(any("2401.99999" in d and "arXiv" in d for d in r_fake_arxiv.diffs))

    def test_p0_2_author_parsing_matching_and_roundtrip(self) -> None:
        # _parse_author_name cases
        self.assertEqual(cite_guard._parse_author_name("Kalman, Rudolf Emil"), ("Kalman", "Rudolf Emil"))
        self.assertEqual(cite_guard._parse_author_name("KALMAN R E"), ("Kalman", "R E"))
        self.assertEqual(cite_guard._parse_author_name("SMITH J"), ("Smith", "J"))
        self.assertEqual(cite_guard._parse_author_name("VAN DER BERG A B"), ("Van Der Berg", "A B"))
        self.assertEqual(cite_guard._parse_author_name("Rudolf Emil Kalman"), ("Kalman", "Rudolf Emil"))
        self.assertEqual(cite_guard._parse_author_name("R.E. Kalman"), ("Kalman", "R.E."))
        self.assertEqual(cite_guard._parse_author_name("John Smith"), ("Smith", "John"))
        self.assertEqual(cite_guard._parse_author_name("张三"), ("张三", ""))
        self.assertEqual(cite_guard._parse_author_name("欧阳修"), ("欧阳修", ""))
        self.assertEqual(cite_guard._parse_author_name(""), ("", ""))
        self.assertEqual(cite_guard._parse_author_name("   "), ("", ""))

        # _format_author_initials roundtrip & compact initials
        self.assertEqual(cite_guard._format_author_initials("KALMAN R E", surname_first=True), "KALMAN R E")
        self.assertEqual(cite_guard._format_author_initials("KALMAN R E", surname_first=False), "R. E. Kalman")
        self.assertEqual(cite_guard._format_author_initials("R.E. Kalman", surname_first=False), "R. E. Kalman")
        self.assertEqual(cite_guard._format_author_initials("R.E. Kalman", surname_first=True), "KALMAN R E")
        self.assertEqual(cite_guard._format_author_initials("VAN DER BERG A B", surname_first=True), "VAN DER BERG A B")
        self.assertEqual(cite_guard._format_author_initials("VAN DER BERG A B", surname_first=False), "A. B. Van Der Berg")

        # Surname matching in verify_reference
        kalman_meta = {
            "title": "A New Approach to Linear Filtering and Prediction Problems",
            "authors": ["R. E. Kalman"],
            "venue": "Journal of Basic Engineering",
            "year": "1960",
            "doi": "10.1115/1.3662552",
            "_source": "crossref-doi",
        }
        for author_variant in ("Kalman, Rudolf Emil", "KALMAN R E", "R.E. Kalman"):
            r = cite_guard.Reference(
                index=1, title=kalman_meta["title"], authors=[author_variant], year="1960", doi=kalman_meta["doi"]
            )
            with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=kalman_meta):
                cite_guard.verify_reference(r)
            self.assertEqual(r.status, "VERIFIED", f"Expected VERIFIED for author '{author_variant}', diffs={r.diffs}")

        # Substring bug fix: 'Wei Ma' MUST NOT match 'Kalman' (even though 'ma' is in 'kalman')
        r_wrong_author = cite_guard.Reference(
            index=2, title=kalman_meta["title"], authors=["Wei Ma"], year="1960", doi=kalman_meta["doi"]
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=kalman_meta):
            cite_guard.verify_reference(r_wrong_author)
        self.assertEqual(r_wrong_author.status, "MISMATCH")
        self.assertTrue(any("First author mismatch" in d for d in r_wrong_author.diffs))

        # Diacritic surname match + empty author safety (no IndexError)
        sch_meta = {
            "title": "Quantization as a Problem of Proper Values",
            "authors": ["E. Schrodinger"],
            "year": "1926",
            "doi": "10.1002/andp.19263840404",
            "_source": "crossref-doi",
        }
        r_diacritic = cite_guard.Reference(
            index=3, title=sch_meta["title"], authors=["Erwin Schrödinger"], year="1926", doi=sch_meta["doi"]
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=sch_meta):
            cite_guard.verify_reference(r_diacritic)
        self.assertEqual(r_diacritic.status, "VERIFIED")

        r_empty_author = cite_guard.Reference(
            index=4, title=kalman_meta["title"], authors=["   ", ""], year="1960", doi=kalman_meta["doi"]
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=kalman_meta):
            cite_guard.verify_reference(r_empty_author)
        self.assertEqual(r_empty_author.status, "VERIFIED")

    def test_p0_3_chinese_and_diacritic_title_similarity(self) -> None:
        self.assertEqual(
            cite_guard.title_similarity("Schrödinger Equation for UAVs", "Schrodinger Equation for UAVs"),
            1.0,
        )
        sim_short = cite_guard.title_similarity("无人机控制方法", "无人机控制算法")
        self.assertGreaterEqual(sim_short, 0.70, f"Unexpectedly low CJK similarity: {sim_short}")

        sim_long = cite_guard.title_similarity(
            "面向复杂扰动的无人机鲁棒轨迹跟踪控制",
            "面向复杂扰动的无人机鲁棒轨迹跟踪控制方法",
        )
        self.assertGreaterEqual(sim_long, 0.85, f"Unexpectedly low CJK similarity: {sim_long}")

        sim_unrelated = cite_guard.title_similarity(
            "基于深度学习的无人机视觉目标检测方法",
            "面向复杂扰动的无人机鲁棒轨迹跟踪控制",
        )
        self.assertLess(sim_unrelated, 0.62)

    def test_p0_4_network_errors_return_unreachable_not_hallucinated(self) -> None:
        # URLError / timeout -> UNREACHABLE
        r_net = cite_guard.Reference(index=1, title="A New Approach to Linear Filtering and Prediction Problems", year="1960")
        with mock.patch.object(cite_guard.urllib.request, "urlopen", side_effect=urllib.error.URLError("timed out")):
            cite_guard.verify_reference(r_net)
        self.assertEqual(r_net.status, "UNREACHABLE")
        self.assertTrue(any("unreachable" in d.lower() or "network" in d.lower() for d in r_net.diffs))

        # HTTP 429 / 503 -> retries then UNREACHABLE
        http_429 = urllib.error.HTTPError("https://api.crossref.org/works/10.1/a", 429, "Too Many Requests", {}, None)
        r_429 = cite_guard.Reference(index=2, title="Real Paper Title", doi="10.1115/1.3662552")
        with mock.patch.object(cite_guard.time, "sleep") as m_sleep, mock.patch.object(
            cite_guard.urllib.request, "urlopen", side_effect=http_429
        ):
            cite_guard.verify_reference(r_429)
        self.assertEqual(r_429.status, "UNREACHABLE")
        self.assertGreaterEqual(m_sleep.call_count, 2)

        # HTTP 429 once then HTTP 200 -> recovers on retry -> VERIFIED
        ok_payload = json.dumps(
            {
                "status": "ok",
                "message": {
                    "title": ["A New Approach to Linear Filtering and Prediction Problems"],
                    "author": [{"given": "R. E.", "family": "Kalman"}],
                    "container-title": ["Journal of Basic Engineering"],
                    "published-print": {"date-parts": [[1960]]},
                    "DOI": "10.1115/1.3662552",
                },
            }
        ).encode("utf-8")

        class _FakeResp:
            def __enter__(self) -> _FakeResp:
                return self

            def __exit__(self, *args: object) -> bool:
                return False

            def read(self) -> bytes:
                return ok_payload

        r_retry_ok = cite_guard.Reference(
            index=3,
            title="A New Approach to Linear Filtering and Prediction Problems",
            authors=["KALMAN R E"],
            year="1960",
            doi="10.1115/1.3662552",
        )
        transient_503 = urllib.error.HTTPError("https://api.crossref.org/works/10.1115%2F1.3662552", 503, "Unavailable", {}, None)
        with mock.patch.object(cite_guard.time, "sleep"), mock.patch.object(
            cite_guard.urllib.request, "urlopen", side_effect=[transient_503, _FakeResp()]
        ):
            cite_guard.verify_reference(r_retry_ok)
        self.assertEqual(r_retry_ok.status, "VERIFIED")

        # HTTP 404 is NOT a network error -> HALLUCINATED when nothing else matches
        http_404 = urllib.error.HTTPError("https://api.crossref.org/works/10.9999%2Fnone", 404, "Not Found", {}, None)
        r_404 = cite_guard.Reference(index=4, doi="10.9999/nonexistent")
        with mock.patch.object(cite_guard.urllib.request, "urlopen", side_effect=http_404):
            cite_guard.verify_reference(r_404)
        self.assertEqual(r_404.status, "HALLUCINATED")

        # CLI report & JSON include UNREACHABLE and do NOT exit with code 2
        md = cite_guard.render_audit_markdown([r_net], style="gbt7714")
        self.assertIn("UNREACHABLE", md)
        self.assertIn("网络不可达 `1`", md)

        with tempfile.TemporaryDirectory() as tmp:
            txt = Path(tmp) / "in.txt"
            txt.write_text('[1] J. Smith, "Real Control Paper," IEEE TAC, 2023.\n', encoding="utf-8")
            stdout_buf = io.StringIO()
            with mock.patch.object(cite_guard.urllib.request, "urlopen", side_effect=urllib.error.URLError("offline")):
                with redirect_stdout(stdout_buf):
                    rc = cite_guard.main(["--file", str(txt), "--json"])
            self.assertEqual(rc, 0)
            payload = json.loads(stdout_buf.getvalue())
            self.assertEqual(payload["summary"]["unreachable"], 1)
            self.assertEqual(payload["summary"]["hallucinated"], 0)

    def test_p0_5_no_enrichment_on_mismatch(self) -> None:
        official_meta = {
            "title": "A New Approach to Linear Filtering and Prediction Problems",
            "authors": ["R. E. Kalman"],
            "venue": "Journal of Basic Engineering",
            "year": "1960",
            "volume": "82",
            "issue": "1",
            "pages": "35-45",
            "doi": "10.1115/1.3662552",
            "_source": "crossref-doi",
        }
        r_mismatch = cite_guard.Reference(
            index=1,
            title=official_meta["title"],
            year="2025",  # mismatched year
            doi=official_meta["doi"],
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value=official_meta):
            cite_guard.verify_reference(r_mismatch, enrich=True)
        self.assertEqual(r_mismatch.status, "MISMATCH")
        # Must NOT silently mutate/enrich missing fields on MISMATCH
        self.assertEqual(r_mismatch.volume, "")
        self.assertEqual(r_mismatch.issue, "")
        self.assertEqual(r_mismatch.pages, "")
        self.assertEqual(r_mismatch.venue, "")
        self.assertEqual(r_mismatch.authors, [])

    def test_p0_6_json_roundtrip_and_utf8_bom(self) -> None:
        bib = """@article{kalman1960,
  author = {Rudolf Emil Kalman},
  title = {A New Approach to Linear Filtering and Prediction Problems},
  journal = {Journal of Basic Engineering},
  year = {1960},
  volume = {82},
  number = {1},
  pages = {35--45}
}
"""
        with tempfile.TemporaryDirectory() as tmp:
            bib_bom = Path(tmp) / "bom.bib"
            bib_bom.write_bytes(b"\xef\xbb\xbf" + bib.encode("utf-8"))

            out1 = io.StringIO()
            with redirect_stdout(out1):
                rc1 = cite_guard.main(["--file", str(bib_bom), "--offline", "--json"])
            self.assertEqual(rc1, 0)
            json_str = out1.getvalue()

            # Feed --json output back via --file (with UTF-8 BOM too!) and via stdin
            json_file = Path(tmp) / "roundtrip.json"
            json_file.write_bytes(b"\xef\xbb\xbf" + json_str.encode("utf-8"))

            loaded_file = cite_guard.load_references(json_file)
            self.assertEqual(len(loaded_file), 1)
            self.assertEqual(loaded_file[0].index, 1)
            self.assertEqual(loaded_file[0].title, "A New Approach to Linear Filtering and Prediction Problems")

            loaded_stdin = cite_guard.load_references(None, raw_text="\ufeff" + json_str)
            self.assertEqual(len(loaded_stdin), 1)
            self.assertEqual(loaded_stdin[0].index, 1)
            self.assertEqual(loaded_stdin[0].raw_text, loaded_file[0].raw_text)
            self.assertNotIn("\\n", loaded_stdin[0].raw_text)

            out2 = io.StringIO()
            with redirect_stdout(out2):
                rc2 = cite_guard.main(["--file", str(json_file), "--offline", "--json"])
            self.assertEqual(rc2, 0)
            self.assertEqual(json.loads(out2.getvalue())["summary"]["total"], 1)

    def test_p0_7_bibtex_hyphenated_keys_and_nested_braces(self) -> None:
        bib = r"""
@article{ros2024,
  author = {Smith, John and Doe, Alice},
  title = {{{ROS 2.0}} {Autonomous} {{UAV}} Navigation},
  short-title = {Short Wrong Title},
  journal = {{{IEEE}} {Transactions} on {{Robotics}}},
  year = {2024},
  pub-year = {1999},
  doi = {https://doi.org/10.1109/TRO.2024.0001}
}
"""
        refs = cite_guard.parse_bibtex(bib)
        self.assertEqual(len(refs), 1)
        r = refs[0]
        self.assertEqual(r.title, "ROS 2.0 Autonomous UAV Navigation")
        self.assertEqual(r.venue, "IEEE Transactions on Robotics")
        self.assertEqual(r.year, "2024")
        self.assertEqual(r.doi, "10.1109/TRO.2024.0001")

    def test_p0_8_plain_text_parser_fixes(self) -> None:
        # 1. Year ignores arXiv ID (2005.14165), access date [2024-03-15], and page range 1950-1968
        r_arxiv = cite_guard.parse_plain_reference_line(
            '[1] T. Brown et al., "Language Models are Few-Shot Learners," 2020. arXiv:2005.14165', 1
        )
        self.assertEqual(r_arxiv.year, "2020")
        self.assertEqual(r_arxiv.arxiv_id, "2005.14165")

        r_access = cite_guard.parse_plain_reference_line(
            "[2] ZHANG S. ROS 2.0 Technical Specification[EB/OL]. (2022-05-01)[2024-03-15]. https://example.com", 2
        )
        self.assertEqual(r_access.year, "2022")
        self.assertEqual(r_access.title, "ROS 2.0 Technical Specification")

        r_pages = cite_guard.parse_plain_reference_line(
            "[3] SMITH J. Robust Control[J]. IEEE TAC, 2023, 68(4): 1950-1968.", 3
        )
        self.assertEqual(r_pages.year, "2023")
        self.assertEqual(r_pages.volume, "68")
        self.assertEqual(r_pages.issue, "4")
        self.assertEqual(r_pages.pages, "1950-1968")

        # 2. GB/T 7714 [C]//Venue without period after [C] + decimal in title
        r_conf = cite_guard.parse_plain_reference_line(
            "[4] SMITH J, DOE A. Optimal Control in ROS 2.0[C]//Proceedings of IEEE ICRA, 2023: 100-105.", 4
        )
        self.assertEqual(r_conf.entry_type, "inproceedings")
        self.assertEqual(r_conf.authors, ["SMITH J", "DOE A"])
        self.assertEqual(r_conf.title, "Optimal Control in ROS 2.0")
        self.assertEqual(r_conf.venue, "Proceedings of IEEE ICRA")
        self.assertEqual(r_conf.year, "2023")
        self.assertEqual(r_conf.pages, "100-105")

        # 3. APA / Harvard 'Author (Year). Title. Venue' with decimal in title
        r_apa = cite_guard.parse_plain_reference_line(
            "Smith, J., & Doe, A. (2023). Model predictive control for ROS 2.0 quadrotors. IEEE Transactions on Robotics, 39(2), 100-115.",
            5,
        )
        self.assertEqual(r_apa.authors, ["Smith, J.", "Doe, A."])
        self.assertEqual(r_apa.year, "2023")
        self.assertEqual(r_apa.title, "Model predictive control for ROS 2.0 quadrotors")
        self.assertEqual(r_apa.venue, "IEEE Transactions on Robotics")
        self.assertEqual(r_apa.volume, "39")
        self.assertEqual(r_apa.issue, "2")
        self.assertEqual(r_apa.pages, "100-115")

        # 4. Volume-less 2024(3): 120-132 MUST NOT parse 2024 as volume
        r_volless = cite_guard.parse_plain_reference_line(
            "[6] 张三, 李四. 基于ROS 2.0的无人机控制[J]. 航空学报, 2024(3): 120-132.", 6
        )
        self.assertEqual(r_volless.title, "基于ROS 2.0的无人机控制")
        self.assertEqual(r_volless.venue, "航空学报")
        self.assertEqual(r_volless.year, "2024")
        self.assertEqual(r_volless.volume, "")
        self.assertEqual(r_volless.issue, "3")
        self.assertEqual(r_volless.pages, "120-132")

        # 5. Quoted-title authors 'Smith, J., and Doe, A.' do NOT split initials into fake authors
        r_quoted = cite_guard.parse_plain_reference_line(
            'Smith, J., and Doe, A., "Robust Control of Drones," IEEE TAC, vol. 68, no. 4, pp. 1950-1968, 2023.', 7
        )
        self.assertEqual(r_quoted.authors, ["Smith, J.", "Doe, A."])
        self.assertEqual(r_quoted.title, "Robust Control of Drones")
        self.assertEqual(r_quoted.year, "2023")

    def test_p0_9_docx_xml_sanitization_and_ecma376_order(self) -> None:
        dirty_lines = [
            "[1] KALMAN R E. Clean\x00Title\x07With\x0bCtrl\x0cChars\x1f[J]. Journal, 1960.",
        ]
        with tempfile.TemporaryDirectory() as tmp:
            out_docx = Path(tmp) / "clean.docx"
            cite_guard.write_references_docx(dirty_lines, out_docx, heading="参考\x01文献")
            with zipfile.ZipFile(out_docx, "r") as zf:
                xml_bytes = zf.read("word/document.xml")
            # Must be valid XML 1.0 with no illegal control chars
            root = ET.fromstring(xml_bytes)
            xml_str = xml_bytes.decode("utf-8")
            self.assertNotRegex(xml_str, r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
            self.assertIn("CleanTitleWithCtrlChars", xml_str)
            self.assertIn("参考文献", xml_str)

            # Check ECMA-376 XSD element order for <w:pPr> and <w:rPr>
            ns = {"w": cite_guard.W_NS}
            paras = root.findall(".//w:body/w:p", ns)
            self.assertEqual(len(paras), 2)

            def local_names(el: ET.Element) -> list[str]:
                return [child.tag.split("}", 1)[-1] for child in list(el)]

            # Heading paragraph (bold=True, hanging=False)
            h_ppr = paras[0].find("w:pPr", ns)
            h_rpr = paras[0].find("w:r/w:rPr", ns)
            assert h_ppr is not None and h_rpr is not None
            self.assertEqual(local_names(h_ppr), ["spacing", "jc"])
            self.assertEqual(local_names(h_rpr), ["rFonts", "b", "bCs", "sz", "szCs"])

            # Reference paragraph (bold=False, hanging=True)
            b_ppr = paras[1].find("w:pPr", ns)
            b_rpr = paras[1].find("w:r/w:rPr", ns)
            assert b_ppr is not None and b_rpr is not None
            self.assertEqual(local_names(b_ppr), ["spacing", "ind", "jc"])
            self.assertEqual(local_names(b_rpr), ["rFonts", "sz", "szCs"])

    def test_p0_10_cli_errors_and_formatters(self) -> None:
        # 1. Genuine format_elsevier_num
        r_els = cite_guard.Reference(
            index=1,
            authors=["John Smith", "Alice Doe"],
            title="Title",
            venue="Journal",
            volume="10",
            issue="2",
            year="2024",
            pages="100-115",
        )
        self.assertEqual(
            cite_guard.format_elsevier_num(r_els),
            "[1] J. Smith, A. Doe, Title, Journal 10 (2) (2024) 100-115.",
        )
        self.assertEqual(
            cite_guard.format_references([r_els], style="elsevier-num"),
            ["[1] J. Smith, A. Doe, Title, Journal 10 (2) (2024) 100-115."],
        )

        # 2. Harvard vs APA (& vs and, Surname Initials, >6 authors et al., empty volume issue, surname sort)
        r_z = cite_guard.Reference(
            index=1,
            authors=["Aaron Zimmerman", "Bob Young"],
            title="Zebra Dynamics",
            venue="Control Journal",
            year="2023",
            volume="",
            issue="3",
            pages="10-20",
        )
        r_a = cite_guard.Reference(
            index=2,
            authors=["Zoe Adams", "Carl Brown"],
            title="Alpha Control",
            venue="Automatica",
            year="2022",
            volume="140",
            issue="2",
            pages="1-12",
        )
        r_many = cite_guard.Reference(
            index=3,
            authors=["A1 One", "A2 Two", "A3 Three", "A4 Four", "A5 Five", "A6 Six", "A7 Seven"],
            title="Many Authors",
            venue="Journal",
            year="2024",
        )

        apa_list = cite_guard.format_references([r_z, r_a], style="apa")
        self.assertTrue(apa_list[0].startswith("Adams, Z., & Brown, C. (2022)."))
        self.assertTrue(apa_list[1].startswith("Zimmerman, A., & Young, B. (2023)."))
        self.assertIn("Control Journal, (3), 10-20.", apa_list[1])

        harv_list = cite_guard.format_references([r_z, r_a], style="harvard")
        self.assertTrue(harv_list[0].startswith("Adams, Z. and Brown, C. (2022)."))
        self.assertTrue(harv_list[1].startswith("Zimmerman, A. and Young, B. (2023)."))

        many_apa = cite_guard.format_harvard_apa(r_many, style="apa")
        self.assertIn("et al.", many_apa)
        self.assertNotIn("Seven", many_apa)

        # 3. GB/T 7714 conference [C]// and volume-less issue 2024(3): 10-20
        r_gbt_conf = cite_guard.Reference(
            index=1,
            entry_type="inproceedings",
            authors=["John Smith"],
            title="Optimal Control",
            venue="Proceedings of IEEE ICRA",
            year="2023",
            pages="100-105",
        )
        self.assertEqual(
            cite_guard.format_gbt7714(r_gbt_conf),
            "[1] SMITH J. Optimal Control[C]//Proceedings of IEEE ICRA, 2023: 100-105.",
        )

        r_gbt_volless = cite_guard.Reference(
            index=2,
            entry_type="article",
            authors=["张三"],
            title="无人机控制",
            venue="航空学报",
            year="2024",
            volume="",
            issue="3",
            pages="10-20",
        )
        self.assertEqual(
            cite_guard.format_gbt7714(r_gbt_volless),
            "[2] 张三. 无人机控制[J]. 航空学报, 2024(3): 10-20.",
        )

        # 4. Clean CLI error handling -> stderr [ERROR] and exit code 1
        with tempfile.TemporaryDirectory() as tmp:
            # FileNotFoundError
            err1 = io.StringIO()
            with redirect_stderr(err1):
                rc_nf = cite_guard.main(["--file", str(Path(tmp) / "missing.bib"), "--offline"])
            self.assertEqual(rc_nf, 1)
            self.assertIn("[ERROR]", err1.getvalue())

            # KeyError (unknown journal preset)
            valid_txt = Path(tmp) / "valid.txt"
            valid_txt.write_text('[1] J. Smith, "Control," IEEE TAC, 2023.\n', encoding="utf-8")
            err2 = io.StringIO()
            with redirect_stderr(err2):
                rc_jp = cite_guard.main(["--file", str(valid_txt), "--offline", "--journal", "no-such-journal-preset-xyz"])
            self.assertEqual(rc_jp, 1)
            self.assertIn("[ERROR]", err2.getvalue())

            # json.JSONDecodeError
            bad_json = Path(tmp) / "bad.json"
            bad_json.write_text("{not valid json", encoding="utf-8")
            err3 = io.StringIO()
            with redirect_stderr(err3):
                rc_json = cite_guard.main(["--file", str(bad_json), "--offline"])
            self.assertEqual(rc_json, 1)
            self.assertIn("[ERROR]", err3.getvalue())

            # zipfile.BadZipFile
            bad_docx = Path(tmp) / "bad.docx"
            bad_docx.write_text("not a zip archive", encoding="utf-8")
            err4 = io.StringIO()
            with redirect_stderr(err4):
                rc_docx = cite_guard.main(["--file", str(bad_docx), "--offline"])
            self.assertEqual(rc_docx, 1)
            self.assertIn("[ERROR]", err4.getvalue())

    # ------------------------------------------------------------------
    # Batch 2 Regression Tests
    # ------------------------------------------------------------------

    @staticmethod
    def _make_fake_jp_repo(root: Path, preset_id: str, style_field: str | None, style_name: str, doi_req: bool) -> Path:
        scripts_dir = root / "scripts"
        scripts_dir.mkdir(parents=True, exist_ok=True)
        cit_dict: dict[str, object] = {
            "style_name": style_name,
            "csl": "ieee",
            "doi_required": doi_req,
            "order": "citation-order",
        }
        if style_field is not None:
            cit_dict["style"] = style_field
        preset_payload = {
            "id": preset_id,
            "short_name": preset_id.upper(),
            "citation": cit_dict,
        }
        (scripts_dir / "resolve_preset.py").write_text(
            f"def find_preset(query):\n    return {preset_payload!r}\n",
            encoding="utf-8",
        )
        return root

    @staticmethod
    def _write_raw_docx(path: Path, paragraphs: list[str]) -> None:
        doc = ET.Element(cite_guard._w("document"))
        body = ET.SubElement(doc, cite_guard._w("body"))
        for txt in paragraphs:
            p = ET.SubElement(body, cite_guard._w("p"))
            r = ET.SubElement(p, cite_guard._w("r"))
            t = ET.SubElement(r, cite_guard._w("t"))
            t.text = txt
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", cite_guard.CONTENT_TYPES_XML)
            zf.writestr("_rels/.rels", cite_guard.RELS_XML)
            zf.writestr("word/document.xml", ET.tostring(doc, encoding="utf-8", xml_declaration=True))

    def test_b2_1_journal_presets_discovery_symlink_env_no_cache_and_aliases(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            jp1 = self._make_fake_jp_repo(tmp_path / "jp1", "custom-a", "aiaa", "IEEE", True)
            jp2 = self._make_fake_jp_repo(tmp_path / "jp2", "custom-b", "apa", "IEEE", False)

            # 1. JOURNAL_PRESETS_DIR switching works without sys.modules['resolve_preset'] caching bug
            #    and prioritizes explicit canonical cit['style'] over style_name/csl fallback
            sys.modules.pop("resolve_preset", None)
            with mock.patch.dict(os.environ, {"JOURNAL_PRESETS_DIR": str(jp1)}):
                res1 = cite_guard.resolve_journal_citation_preset("anything")
            self.assertEqual(res1["id"], "custom-a")
            self.assertEqual(res1["style"], "aiaa")
            self.assertTrue(res1["doi_required"])
            self.assertNotIn("resolve_preset", sys.modules)

            with mock.patch.dict(os.environ, {"JOURNAL_PRESETS_DIR": str(jp2)}):
                res2 = cite_guard.resolve_journal_citation_preset("anything")
            self.assertEqual(res2["id"], "custom-b")
            self.assertEqual(res2["style"], "apa")
            self.assertFalse(res2["doi_required"])
            self.assertNotIn("resolve_preset", sys.modules)

            # 2. Un-resolved symlink sibling discovery (~/.agents/skills/cite-guard -> real_repo)
            real_cg = tmp_path / "real-src" / "cite-guard"
            (real_cg / "scripts").mkdir(parents=True)
            real_script = real_cg / "scripts" / "cite_guard.py"
            real_script.write_text("# stub\n", encoding="utf-8")

            skills_dir = tmp_path / "fake-skills"
            skills_dir.mkdir()
            symlink_cg = skills_dir / "cite-guard"
            try:
                symlink_cg.symlink_to(real_cg, target_is_directory=True)
            except OSError:
                if os.name != "nt":
                    raise
            sibling_jp = self._make_fake_jp_repo(skills_dir / "journal-presets", "sym-jp", "harvard", "Harvard", False)

            with mock.patch.dict(os.environ, {"JOURNAL_PRESETS_DIR": ""}, clear=False), mock.patch.object(
                cite_guard, "__file__", str(symlink_cg / "scripts" / "cite_guard.py")
            ), mock.patch.object(cite_guard, "REPO_ROOT", real_cg), mock.patch.object(
                Path, "home", return_value=tmp_path / "empty-home"
            ):
                found = cite_guard.find_journal_presets_repo()
            self.assertEqual(found, sibling_jp)

            # 3. AI Agent skills dir discovery (~/.agents/skills/journal-presets)
            fake_home = tmp_path / "agent-home"
            agent_jp = self._make_fake_jp_repo(
                fake_home / ".agents" / "skills" / "journal-presets", "agent-jp", "gbt7714", "GB/T 7714", False
            )
            with mock.patch.dict(os.environ, {"JOURNAL_PRESETS_DIR": ""}, clear=False), mock.patch.object(
                cite_guard, "__file__", str(real_script)
            ), mock.patch.object(cite_guard, "REPO_ROOT", real_cg), mock.patch.object(
                Path, "home", return_value=fake_home
            ):
                found_agent = cite_guard.find_journal_presets_repo()
            self.assertEqual(found_agent, agent_jp)

        # 4. Standalone built-in alias resolution when journal-presets repo is unavailable
        with mock.patch.object(cite_guard, "find_journal_presets_repo", return_value=None):
            self.assertEqual(cite_guard.resolve_journal_citation_preset("JGCD")["id"], "aiaa-jgcd")
            self.assertTrue(cite_guard.resolve_journal_citation_preset("JGCD")["doi_required"])
            self.assertEqual(cite_guard.resolve_journal_citation_preset("TRO")["id"], "ieee-tro")
            self.assertEqual(cite_guard.resolve_journal_citation_preset("TAC")["id"], "ieee-tac")
            self.assertEqual(cite_guard.resolve_journal_citation_preset("HKXB")["id"], "hkxb-cn")
            self.assertEqual(cite_guard.resolve_journal_citation_preset("航空学报")["id"], "hkxb-cn")
            self.assertEqual(cite_guard.resolve_journal_citation_preset("自动化学报")["id"], "aas-cn")
            self.assertEqual(cite_guard.resolve_journal_citation_preset("thesis")["id"], "cn-thesis-default")
            self.assertEqual(cite_guard.resolve_journal_citation_preset("cn-thesis")["id"], "cn-thesis-default")

    def test_b2_2_docx_numbered_headings_stop_sections_and_no_heading_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)

            # Numbered/spaced headings + trailing stop sections
            heading_cases = [
                ("7. 参考文献", "致谢"),
                ("5 References", "Acknowledgements"),
                ("参 考 文 献", "作者简介：张三，博士研究生。"),
                ("References:", "Appendix A: Proof of Theorem 1"),
                ("Bibliography", "Biography"),
            ]
            for idx, (ref_heading, stop_heading) in enumerate(heading_cases):
                docx_path = tmp_path / f"case_{idx}.docx"
                self._write_raw_docx(
                    docx_path,
                    [
                        "1. Introduction",
                        "This manuscript studies quadrotor trajectory tracking.",
                        ref_heading,
                        "[1] KALMAN R E. A New Approach to Linear Filtering[J]. Journal of Basic Engineering, 1960, 82(1): 35-45.",
                        "[2] 张三, 李四. 无人机鲁棒轨迹跟踪控制[J]. 航空学报, 2024, 45(3): 120-132.",
                        stop_heading,
                        "This trailing content must NOT be parsed as a reference.",
                        "[99] Not a real reference inside trailing section.",
                    ],
                )
                parsed = cite_guard.parse_docx_references(docx_path)
                self.assertEqual(len(parsed), 2, f"Failed for heading={ref_heading!r}, stop={stop_heading!r}")
                self.assertEqual(parsed[0].year, "1960")
                self.assertEqual(parsed[1].year, "2024")

            # No heading found: must ONLY extract numbered reference lines, NOT body prose
            no_head_docx = tmp_path / "no_heading.docx"
            self._write_raw_docx(
                no_head_docx,
                [
                    "Abstract: This paper investigates autonomous drone flight.",
                    "In [1], the authors introduced linear filtering.",
                    "[1] KALMAN R E. Linear Filtering[J]. J. Basic Eng., 1960.",
                    "【2】 张三. 无人机控制[J]. 航空学报, 2024.",
                    "（3） 李四. 飞行器导航[J]. 宇航学报, 2023.",
                    "This concluding paragraph is not a reference.",
                ],
            )
            parsed_nh = cite_guard.parse_docx_references(no_head_docx)
            self.assertEqual(len(parsed_nh), 3)
            self.assertEqual(parsed_nh[0].year, "1960")
            self.assertEqual(parsed_nh[1].authors, ["张三"])
            self.assertEqual(parsed_nh[2].authors, ["李四"])

    def test_b2_3_bibtex_corporate_authors_latex_accents_comments_and_escaping(self) -> None:
        bib = r"""
% @article{line_commented_out, title = {Should be ignored}, year = {2020}}
@comment{
  @article{comment_block_entry,
    title = {Must be skipped even with {nested} braces},
    year = {2021}
  }
}
@techreport{nasa1969apollo,
  % year = {1999},
  author = {{National Aeronautics and Space Administration} and M{\"u}ller, Hans and Garc{\'i}a, Jos{\'e}},
  title = {Guidance \& Navigation: 100\% Robust Fran{\c{c}}ais, Espa{\~n}ol, Alcal{\`a}, Na\"ive~Control},
  institution = {NASA Langley Research Center},
  year = {1969},
  pages = {10-25},
  url = {https://ntrs.nasa.gov/citations/1969_01%20test}
}
@misc{ros2spec,
  author = {{NASA}},
  title = {ROS 2 Specification},
  howpublished = {\url{https://docs.ros.org/en/humble/}},
  year = {2023}
}
@book{edited2022,
  editor = {Alvarez, Mar\'ia and Ren\'e, L.},
  title = {Handbook of Control},
  publisher = {Springer & Verlag},
  year = {2022}
}
"""
        refs = cite_guard.parse_bibtex(bib)
        self.assertEqual(len(refs), 3)

        tr = refs[0]
        self.assertEqual(tr.citekey, "nasa1969apollo")
        self.assertEqual(len(tr.authors), 3)
        self.assertEqual(tr.authors[0], "{National Aeronautics and Space Administration}")
        self.assertEqual(tr.authors[1], "Müller, Hans")
        self.assertEqual(tr.authors[2], "García, José")
        self.assertIn("Guidance & Navigation: 100% Robust Français, Español, Alcalà, Naïve Control", tr.title)
        self.assertEqual(tr.venue, "NASA Langley Research Center")
        self.assertEqual(tr.year, "1969")
        self.assertEqual(tr.url, "https://ntrs.nasa.gov/citations/1969_01%20test")

        # Corporate author formatting across all styles (never scrambled into initials!)
        self.assertIn("National Aeronautics and Space Administration, MÜLLER H, GARCÍA J", cite_guard.format_gbt7714(tr))
        self.assertIn("National Aeronautics and Space Administration, H. Müller, and J. García", cite_guard.format_ieee(tr))
        self.assertIn("National Aeronautics and Space Administration, H. Müller, and J. García", cite_guard.format_aiaa(tr))
        self.assertIn("National Aeronautics and Space Administration, Müller, H. and García, J.", cite_guard.format_harvard_apa(tr, style="harvard"))

        misc_r = refs[1]
        self.assertEqual(misc_r.authors, ["{NASA}"])
        self.assertEqual(misc_r.url, "https://docs.ros.org/en/humble/")
        self.assertIn("[1] NASA,", cite_guard.format_ieee(cite_guard.Reference(index=1, authors=["{NASA}"], title="Spec", year="2023")))

        book_r = refs[2]
        self.assertEqual(book_r.authors, ["Alvarez, María", "René, L."])
        self.assertEqual(book_r.publisher, "Springer & Verlag")

        # BibTeX export: escaping %, &, _, #, $ (not doi/url), publisher, url, eprint/archivePrefix, school/institution, -- pages, citekey via _parse_author_name
        phd = cite_guard.Reference(
            index=1,
            entry_type="phdthesis",
            authors=["VAN DER BERG A B"],
            title="H_inf 100% Control #1 ($50 & up)",
            venue="MIT Aero/Astro",
            publisher="MIT Press & Co",
            year="2024",
            pages="35-45",
            doi="10.1109/TRO_2024.0001",
            arxiv_id="2401.12345",
            url="https://example.com/a_b?x=1&y=2#sec%201",
        )
        bib_out = cite_guard.format_bibtex_list([tr, phd])
        self.assertIn("institution = {NASA Langley Research Center},", bib_out)
        self.assertIn("author = {{National Aeronautics and Space Administration} and", bib_out)
        self.assertIn("@phdthesis{vanderberg2024hinf,", bib_out)
        self.assertIn(r"title = {H\_inf 100\% Control \#1 (\$50 \& up)},", bib_out)
        self.assertIn("school = {MIT Aero/Astro},", bib_out)
        self.assertIn(r"publisher = {MIT Press \& Co},", bib_out)
        self.assertIn("pages = {35--45},", bib_out)
        self.assertIn("doi = {10.1109/TRO_2024.0001},", bib_out)
        self.assertIn("eprint = {2401.12345},", bib_out)
        self.assertIn("archivePrefix = {arXiv},", bib_out)
        self.assertIn("url = {https://example.com/a_b?x=1&y=2#sec%201},", bib_out)

    def test_b2_4_plain_text_arxiv_pre2007_double_dash_cn_markers_and_md_slicing(self) -> None:
        # 1. https://arxiv.org/abs/... and pre-2007 arXiv IDs (cs/0112017)
        r_url_arxiv = cite_guard.parse_plain_reference_line(
            '[1] J. Smith, "Modern Control," 2023. https://arxiv.org/abs/2301.07041v2', 1
        )
        self.assertEqual(r_url_arxiv.arxiv_id, "2301.07041v2")
        self.assertEqual(r_url_arxiv.year, "2023")
        self.assertEqual(r_url_arxiv.url, "https://arxiv.org/abs/2301.07041v2")

        r_pre2007 = cite_guard.parse_plain_reference_line(
            '[2] A. Doe, "Early Distributed Algorithms," 2001. https://arxiv.org/abs/cs/0112017', 2
        )
        self.assertEqual(r_pre2007.arxiv_id, "cs/0112017")
        self.assertEqual(r_pre2007.year, "2001")

        # 2. Double-dash pp. 100--115 + 【1】 / （2） markers
        r_dd = cite_guard.parse_plain_reference_line(
            '【1】 J. Smith, "Double Dash Pages," IEEE TAC, vol. 68, pp. 100--115, 2023.', 1
        )
        self.assertEqual(r_dd.authors, ["J. Smith"])
        self.assertEqual(r_dd.pages, "100-115")

        r_cn_paren = cite_guard.parse_plain_reference_line(
            "（2） 张三. 无人机控制[J]. 航空学报, 2024, 45(3): 100--115.", 2
        )
        self.assertEqual(r_cn_paren.authors, ["张三"])
        self.assertEqual(r_cn_paren.pages, "100-115")

        # 3. Markdown document ## References / ## 参考文献 section slicing
        md_en = """# Quadrotor Control Paper

## 1. Introduction
This paragraph is manuscript prose and must not become a reference.

## References
[1] J. Smith, "Control One," IEEE TAC, 2023.
[2] A. Doe, "Control Two," Automatica, 2022.

## Appendix
Proof of Theorem 1 goes here.
"""
        refs_en = cite_guard.parse_plain_text(md_en)
        self.assertEqual(len(refs_en), 2)
        self.assertEqual(refs_en[0].title, "Control One")
        self.assertEqual(refs_en[1].title, "Control Two")

        md_zh = """# 无人机论文

正文内容，不应被解析为参考文献。

## 参考文献
[1] 张三. 飞行控制[J]. 航空学报, 2024.

## 致谢
感谢资助。
"""
        refs_zh = cite_guard.parse_plain_text(md_zh)
        self.assertEqual(len(refs_zh), 1)
        self.assertEqual(refs_zh[0].title, "飞行控制")

    def test_b2_5_linter_cn_fullwidth_cjk_dup_doi_norm_and_doi_flag_separation(self) -> None:
        # 1. Chinese full-width punctuation inside Chinese reference + short CJK dup (>=4 chars) + DOI URL normalization
        r1 = cite_guard.Reference(
            index=1,
            raw_text="[1] 张三. 飞行控制[J]. 航空学报，2024（3）：10-20。",
            title="飞行控制",
            authors=["张三"],
            venue="航空学报",
            year="2024",
            doi="https://doi.org/10.1109/TAC.2024.0001",
        )
        r2 = cite_guard.Reference(
            index=2,
            raw_text="[2] 李四. 飞行控制[J]. 航空学报, 2024.",
            title="飞行控制",
            authors=["李四"],
            venue="航空学报",
            year="2024",
            doi="http://dx.doi.org/10.1109/tac.2024.0001",
        )
        r3 = cite_guard.Reference(
            index=3,
            raw_text="[3] 王五. 无人机[J]. 航空学报, 2024.",
            title="无人机",
            authors=["王五"],
            venue="航空学报",
            year="2024",
        )
        r4 = cite_guard.Reference(
            index=4,
            raw_text="[4] 赵六. 无人机[J]. 航空学报, 2024.",
            title="无人机",
            authors=["赵六"],
            venue="航空学报",
            year="2024",
        )
        cite_guard.lint_references([r1, r2, r3, r4], doi_required=False)
        self.assertTrue(any("Full-width Chinese punctuation" in w and "GB/T 7714" in w for w in r1.lint_warnings))
        self.assertTrue(any("Duplicate DOI" in w for w in r2.lint_warnings))
        self.assertTrue(any("Duplicate title" in w for w in r2.lint_warnings))
        self.assertFalse(any("Duplicate title" in w for w in r4.lint_warnings))

        # 2. Separate --doi (display DOI) from doi_required (journal mandate warning)
        with tempfile.TemporaryDirectory() as tmp:
            bib_file = Path(tmp) / "nodoi.bib"
            bib_file.write_text(
                """@article{a2024,
  author = {John Smith},
  title = {Control Without DOI},
  journal = {IEEE TAC},
  year = {2024}
}
@article{b2024,
  author = {Alice Doe},
  title = {Control With DOI},
  journal = {IEEE TAC},
  year = {2024},
  doi = {10.1109/TAC.2024.0002}
}
""",
                encoding="utf-8",
            )
            out_doi = io.StringIO()
            with redirect_stdout(out_doi):
                rc1 = cite_guard.main(["--file", str(bib_file), "--offline", "--style", "ieee", "--doi", "--json"])
            self.assertEqual(rc1, 0)
            p1 = json.loads(out_doi.getvalue())
            # Shows DOI for entry 2, but does NOT warn "Missing DOI (required by target journal)" for entry 1
            self.assertIn("doi: 10.1109/TAC.2024.0002", p1["formatted"][1])
            self.assertFalse(any("Missing DOI" in w for w in p1["references"][0]["lint_warnings"]))

            out_jp = io.StringIO()
            with redirect_stdout(out_jp):
                rc2 = cite_guard.main(["--file", str(bib_file), "--offline", "--journal", "aiaa-jgcd", "--json"])
            self.assertEqual(rc2, 0)
            p2 = json.loads(out_jp.getvalue())
            self.assertTrue(any("Missing DOI (required by target journal)" in w for w in p2["references"][0]["lint_warnings"]))

    def test_b2_6_online_metadata_jats_multiyear_singlepage_and_arxiv_doi(self) -> None:
        # 1. Crossref JATS/HTML tag stripping + multi-year published-print / published-online / issued
        cr_msg = {
            "title": ["<i>In Situ</i> H<sub>2</sub>O &amp; Optimal Control"],
            "author": [{"given": "John", "family": "Smith"}],
            "container-title": ["IEEE <i>TAC</i> &amp; Automation"],
            "published-print": {"date-parts": [[2024, 2, 1]]},
            "published-online": {"date-parts": [[2023, 11, 5]]},
            "issued": {"date-parts": [[2023, 11, 5]]},
            "DOI": "10.1109/TAC.2023.12345",
        }
        meta = cite_guard._extract_crossref_meta(cr_msg)
        self.assertEqual(meta["title"], "In Situ H2O & Optimal Control")
        self.assertEqual(meta["venue"], "IEEE TAC & Automation")
        self.assertEqual(meta["year"], "2024")
        self.assertEqual(meta["years"], ["2024", "2023"])

        # Citing online year (2023) MUST verify against multi-year Crossref metadata without false MISMATCH
        r_online_yr = cite_guard.Reference(
            index=1,
            title="In Situ H2O & Optimal Control",
            authors=["J. Smith"],
            year="2023",
            doi="10.1109/TAC.2023.12345",
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value={**meta, "_source": "crossref-doi"}):
            cite_guard.verify_reference(r_online_yr)
        self.assertEqual(r_online_yr.status, "VERIFIED")

        # Wrong year (2019) still triggers MISMATCH
        r_wrong_yr = cite_guard.Reference(
            index=2,
            title="In Situ H2O & Optimal Control",
            authors=["J. Smith"],
            year="2019",
            doi="10.1109/TAC.2023.12345",
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi", return_value={**meta, "_source": "crossref-doi"}):
            cite_guard.verify_reference(r_wrong_yr)
        self.assertEqual(r_wrong_yr.status, "MISMATCH")

        # 2. OpenAlex HTML stripping + single-page "110850-110850" deduplication
        oa_resp = {
            "results": [
                {
                    "display_name": "Robust <i>H</i><sub>&infin;</sub> &amp; MPC Control",
                    "authorships": [{"author": {"display_name": "John Smith"}}],
                    "primary_location": {"source": {"display_name": "Aerospace Science &amp; Technology"}},
                    "biblio": {"volume": "140", "issue": "1", "first_page": "110850", "last_page": "110850"},
                    "publication_year": 2024,
                    "doi": "https://doi.org/10.1016/j.ast.2024.110850",
                }
            ]
        }
        with mock.patch.object(cite_guard, "_http_get_json", return_value=oa_resp):
            oa_meta = cite_guard._lookup_openalex_title("Robust H∞ & MPC Control")
        assert oa_meta is not None
        self.assertEqual(oa_meta["title"], "Robust H∞ & MPC Control")
        self.assertEqual(oa_meta["venue"], "Aerospace Science & Technology")
        self.assertEqual(oa_meta["pages"], "110850")

        # 3. 10.48550/arXiv.* DOI routes directly to _lookup_arxiv (not Crossref)
        arxiv_meta = {
            "title": "Attention Is All You Need",
            "authors": ["Ashish Vaswani"],
            "venue": "arXiv preprint arXiv:1706.03762",
            "year": "2017",
            "volume": "",
            "issue": "",
            "pages": "",
            "doi": "10.48550/arXiv.1706.03762",
            "publisher": "arXiv",
            "_source": "arxiv",
        }
        r_arxiv_doi = cite_guard.Reference(
            index=3,
            title="Attention Is All You Need",
            authors=["A. Vaswani"],
            year="2017",
            doi="https://doi.org/10.48550/arXiv.1706.03762",
        )
        with mock.patch.object(cite_guard, "_lookup_crossref_doi") as m_cr, mock.patch.object(
            cite_guard, "_lookup_arxiv", return_value=arxiv_meta
        ) as m_ax:
            cite_guard.verify_reference(r_arxiv_doi)
        m_cr.assert_not_called()
        m_ax.assert_called_once_with("1706.03762")
        self.assertEqual(r_arxiv_doi.status, "VERIFIED")
        self.assertEqual(r_arxiv_doi.arxiv_id, "1706.03762")

    def test_b2_7_cli_tty_bibtex_json_md_escape_and_formatter_fixes(self) -> None:
        # 1. Interactive TTY without --file returns helpful usage error (code 1)
        fake_tty = mock.MagicMock()
        fake_tty.isatty.return_value = True
        err_buf = io.StringIO()
        with mock.patch.object(sys, "stdin", fake_tty), redirect_stderr(err_buf):
            rc_tty = cite_guard.main(["--offline"])
        self.assertEqual(rc_tty, 1)
        self.assertIn("[ERROR]", err_buf.getvalue())
        self.assertIn("--file", err_buf.getvalue())

        # 2. --style bibtex --json includes "bib_text"
        with tempfile.TemporaryDirectory() as tmp:
            txt = Path(tmp) / "in.txt"
            txt.write_text('[1] R. E. Kalman, "Linear Filtering," J. Basic Eng., 1960.\n', encoding="utf-8")
            out_buf = io.StringIO()
            with redirect_stdout(out_buf):
                rc_bib = cite_guard.main(["--file", str(txt), "--offline", "--style", "bibtex", "--json"])
            self.assertEqual(rc_bib, 0)
            payload = json.loads(out_buf.getvalue())
            self.assertIn("bib_text", payload)
            self.assertIn("@article{", payload["bib_text"])
            self.assertIn("Linear Filtering", payload["bib_text"])

        # 3. Markdown audit table escapes | and newlines
        r_pipe = cite_guard.Reference(
            index=1,
            title="A | B\nSecond Line",
            status="MISMATCH",
            diffs=["Conflict | detail\nline2"],
        )
        md = cite_guard.render_audit_markdown([r_pipe], style="gbt7714")
        table_rows = [ln for ln in md.splitlines() if ln.startswith("| 1 |")]
        self.assertEqual(len(table_rows), 1)
        self.assertIn(r"A \| B Second Line", table_rows[0])
        self.assertIn(r"Conflict \| detail line2", table_rows[0])

        # 4. GB/T 7714: authorless Chinese -> 佚名, [M] includes publisher, [EB/OL] includes url
        r_cn_anon = cite_guard.Reference(index=1, title="无人机集群协同控制", venue="航空学报", year="2024")
        self.assertTrue(cite_guard.format_gbt7714(r_cn_anon).startswith("[1] 佚名."))

        r_book = cite_guard.Reference(
            index=2,
            entry_type="book",
            authors=["Weiping Li"],
            title="Applied Nonlinear Control",
            publisher="Prentice Hall",
            year="1991",
            pages="10-30",
        )
        self.assertEqual(
            cite_guard.format_gbt7714(r_book),
            "[2] LI W. Applied Nonlinear Control[M]. Prentice Hall, 1991: 10-30.",
        )

        r_web = cite_guard.Reference(
            index=3,
            entry_type="misc",
            authors=["ZHANG S"],
            title="ROS 2 Specification",
            year="2023",
            url="https://docs.ros.org",
        )
        self.assertEqual(
            cite_guard.format_gbt7714(r_web),
            "[3] ZHANG S. ROS 2 Specification[EB/OL]. 2023. https://docs.ros.org",
        )

        # 5. IEEE @inproceedings adds "in " (without doubling) + IEEE/AIAA empty year/pages have no trailing comma
        r_conf = cite_guard.Reference(
            index=1,
            entry_type="inproceedings",
            authors=["John Smith"],
            title="Optimal Control",
            venue="Proc. IEEE ICRA",
            pages="100-105",
            year="2023",
        )
        self.assertEqual(
            cite_guard.format_ieee(r_conf),
            '[1] J. Smith, "Optimal Control," in Proc. IEEE ICRA, pp. 100-105, 2023.',
        )
        r_conf_already_in = cite_guard.Reference(
            index=2,
            entry_type="inproceedings",
            authors=["John Smith"],
            title="Optimal Control",
            venue="In Proc. IEEE ICRA",
            year="2023",
        )
        self.assertNotIn("in In", cite_guard.format_ieee(r_conf_already_in))

        r_no_yr = cite_guard.Reference(index=3, authors=["John Smith"], title="No Year Paper", venue="IEEE TAC", pages="10-20")
        ieee_no_yr = cite_guard.format_ieee(r_no_yr)
        self.assertTrue(ieee_no_yr.endswith("pp. 10-20."))
        self.assertFalse(ieee_no_yr.endswith(","))

        r_no_pg = cite_guard.Reference(
            index=4, authors=["John Smith"], title="No Pages Paper", venue="AIAA Journal", year="2024", doi="10.2514/1.J00001"
        )
        aiaa_no_pg = cite_guard.format_aiaa(r_no_pg)
        self.assertEqual(
            aiaa_no_pg,
            '[4] J. Smith, "No Pages Paper," AIAA Journal, 2024. https://doi.org/10.2514/1.J00001',
        )

        r_bare = cite_guard.Reference(index=5, authors=["John Smith"], title="Title Only")
        self.assertEqual(cite_guard.format_ieee(r_bare), '[5] J. Smith, "Title Only."')
        self.assertEqual(cite_guard.format_aiaa(r_bare), '[5] J. Smith, "Title Only."')

    def test_skill_metadata_and_openai_yaml(self) -> None:
        import re

        root = Path(__file__).resolve().parent.parent
        skill_txt = (root / "SKILL.md").read_text(encoding="utf-8")
        m = re.match(r"^---\n(.*?)\n---\n", skill_txt, flags=re.DOTALL)
        self.assertIsNotNone(m)
        fm = m.group(1)
        self.assertIn("name: cite-guard", fm)
        desc = " ".join(
            line.strip()
            for line in fm.splitlines()
            if not line.startswith("name:") and not line.startswith("description:")
        )
        self.assertGreaterEqual(len(desc), 40)
        self.assertLessEqual(len(desc), 300)

        oa_yaml = (root / "agents" / "openai.yaml").read_text(encoding="utf-8")
        self.assertIn("display_name:", oa_yaml)
        self.assertIn("$cite-guard", oa_yaml)
        self.assertIn("allow_implicit_invocation:", oa_yaml)


if __name__ == "__main__":
    unittest.main()
