"""Integration tests: Markdown-First CLI build, Tier 2 banner & effective_tier, sanitize CLI."""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[2]


class IntegrationPipelineTests(unittest.TestCase):
    def test_run_py_build_tier2_ab_and_overwrite_and_markdown_first(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out_dir = root / "ab-t2"
            res = subprocess.run(
                [
                    sys.executable, "-B", "-X", "utf8", str(ROOT / "scripts/run.py"),
                    "build", str(ROOT / "examples/complete.json"),
                    "--out", str(out_dir), "--draft-only",
                ],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
            )
            self.assertEqual(res.returncode, 0, res.stdout + res.stderr)
            payload = json.loads(res.stdout)
            self.assertTrue(payload["ok"])
            self.assertEqual(payload["effective_tier"], 2)
            self.assertEqual(payload["tier"], 2)
            self.assertEqual(len(payload["warnings"]), 2)
            rep_md = Path(payload["compliance_report_md"]).read_text("utf-8")
            self.assertIn("未分页验证警示", rep_md)

            # Re-running with --overwrite must succeed cleanly
            res2 = subprocess.run(
                [
                    sys.executable, "-B", "-X", "utf8", str(ROOT / "scripts/run.py"),
                    "build", str(ROOT / "examples/complete.json"),
                    "--out", str(out_dir), "--draft-only", "--overwrite", "--compact",
                ],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
            )
            self.assertEqual(res2.returncode, 0, res2.stdout + res2.stderr)

            # Markdown-First direct compile via run.py build paper.md
            ev = root / "evidence.json"
            ev.write_text(json.dumps({
                "stage": "complete",
                "claims": [{"text": "本文验证了 Markdown 直出编译链路。", "basis": "provided", "evidence": "集成测试"}],
            }, ensure_ascii=False), encoding="utf-8")
            md = root / "paper.md"
            md.write_text(
                "---\n"
                "title: 集成测试样稿\n"
                "document_type: 实验报告\n"
                "author: 测试\n"
                "toc: false\n"
                "evidence: evidence.json\n"
                "stage: complete\n"
                "---\n"
                "## 1　结论\n\n"
                "本文验证了 Markdown 直出编译链路。\n",
                encoding="utf-8",
            )
            md_out = root / "md-build"
            res3 = subprocess.run(
                [
                    sys.executable, "-B", "-X", "utf8", str(ROOT / "scripts/run.py"),
                    "build", str(md), "--out", str(md_out), "--draft-only",
                ],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
            )
            self.assertEqual(res3.returncode, 0, res3.stdout + res3.stderr)
            self.assertTrue(json.loads(res3.stdout)["ok"])


if __name__ == "__main__":
    unittest.main()
