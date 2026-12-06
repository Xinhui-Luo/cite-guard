#!/usr/bin/env python3
"""Unit tests for cite-guard parser, linter, journal-presets integration, formatters, and docx export."""

from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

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


if __name__ == "__main__":
    unittest.main()
