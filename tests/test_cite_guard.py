#!/usr/bin/env python3
"""Unit tests for cite-guard parser, linter, journal-presets integration, formatters, and docx export."""

from __future__ import annotations

import io
import json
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


if __name__ == "__main__":
    unittest.main()
