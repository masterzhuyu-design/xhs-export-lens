from __future__ import annotations

import csv
import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "analyze-xhs-account-export.py"


class XiaohongshuAccountExportTests(unittest.TestCase):
    def run_analyzer(self, path: Path) -> tuple[dict, str]:
        completed = subprocess.run(
            [sys.executable, "-B", str(SCRIPT), str(path)],
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)
        return json.loads(completed.stdout), completed.stdout

    def test_csv_is_descriptive_private_and_write_free(self) -> None:
        secrets = [f"PRIVATE-TITLE-{index}" for index in range(1, 7)]
        with tempfile.TemporaryDirectory() as temporary:
            folder = Path(temporary)
            source = folder / "account.csv"
            with source.open("w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.DictWriter(
                    handle,
                    fieldnames=[
                        "笔记标题",
                        "发布时间",
                        "曝光量",
                        "阅读量",
                        "点赞量",
                        "收藏量",
                        "PRIVATE-UNMAPPED-HEADER",
                    ],
                )
                writer.writeheader()
                for index, secret in enumerate(secrets, start=1):
                    writer.writerow(
                        {
                            "笔记标题": secret,
                            "发布时间": f"2026-08-{index:02d}",
                            "曝光量": index * 100,
                            "阅读量": index * 10,
                            "点赞量": index,
                            "收藏量": index * 2,
                            "PRIVATE-UNMAPPED-HEADER": f"PRIVATE-CELL-{index}",
                        }
                    )
            before = {item.name for item in folder.iterdir()}
            result, stdout = self.run_analyzer(source)
            after = {item.name for item in folder.iterdir()}

        self.assertEqual(before, after)
        self.assertEqual(result["schema"], "xhs-local-account-export-analytics-v1")
        self.assertEqual(result["status"], "ready")
        self.assertEqual(result["row_count"], 6)
        self.assertEqual(result["sample_guard"]["level"], "hypothesis_only")
        self.assertEqual(result["metric_distributions"]["likes"]["median"], 3.5)
        self.assertEqual(result["derived_rate_distributions"]["read_per_impression"]["median"], 0.1)
        self.assertEqual(result["decision_boundary"]["causal_authority"], "descriptive_only")
        self.assertFalse(result["decision_boundary"]["may_replace_live_account_snapshot"])
        self.assertFalse(result["decision_boundary"]["may_enter_single_change_decision"])
        self.assertFalse(result["safety"]["network_access"])
        self.assertEqual(result["safety"]["filesystem_writes"], [])
        self.assertFalse(result["safety"]["row_level_content_emitted"])
        self.assertEqual(result["column_mapping"]["unmapped_count"], 1)
        self.assertNotIn("PRIVATE-UNMAPPED-HEADER", stdout)
        self.assertNotIn("PRIVATE-CELL-1", stdout)
        for secret in secrets:
            self.assertNotIn(secret, stdout)

    def test_padded_headers_and_zero_denominators(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "synthetic.tsv"
            source.write_bytes(" 曝光量 \t 阅读量 \t点赞\n1万\t2千\t200\n0\t0\t0\n".encode("gb18030"))
            result, _ = self.run_analyzer(source)
        self.assertEqual(result["metric_distributions"]["reads"]["max"], 2000)
        ratios = result["derived_rate_distributions"]
        self.assertEqual(ratios["read_per_impression"]["n"], 1)
        self.assertEqual(ratios["read_per_impression"]["median"], 0.2)
        self.assertEqual(ratios["like_per_read"]["median"], 0.1)

    def test_sample(self) -> None:
        result, _ = self.run_analyzer(ROOT / "examples" / "sample.csv")
        self.assertEqual(result["row_count"], 6)
        self.assertEqual(result["metric_distributions"]["reads"]["median"], 135)
        self.assertEqual(result["derived_rate_distributions"]["read_per_impression"]["n"], 5)

    def test_small_sample_cannot_claim_a_pattern(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "tiny.csv"
            source.write_text("标题,阅读量,点赞量\nA,10,1\nB,20,2\n", encoding="utf-8")
            result, _ = self.run_analyzer(source)
        self.assertEqual(result["sample_guard"]["level"], "row_only_no_pattern_claim")
        self.assertFalse(result["sample_guard"]["may_generate_hypothesis"])

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl not installed")
    def test_xlsx_uses_the_same_public_contract(self) -> None:
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "account.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["title", "publish_time", "impressions", "views", "likes"])
            for index in range(1, 6):
                sheet.append([f"XLSX-SECRET-{index}", f"2026-08-{index:02d}", 100, 10, index])
            workbook.save(source)
            workbook.close()
            result, stdout = self.run_analyzer(source)
        self.assertEqual(result["input"]["format"], "xlsx")
        self.assertEqual(result["sample_guard"]["level"], "hypothesis_only")
        self.assertNotIn("XLSX-SECRET-1", stdout)

    def test_source_has_no_network_or_output_file_surface(self) -> None:
        source = SCRIPT.read_text(encoding="utf-8")
        forbidden = (
            "import requests",
            "from requests",
            "import urllib",
            "from urllib",
            "import socket",
            "from socket",
            "import subprocess",
            "os.system",
            "Path.write_text",
            "Path.write_bytes",
            'add_argument("--output"',
        )
        for token in forbidden:
            self.assertNotIn(token, source)


if __name__ == "__main__":
    unittest.main()
