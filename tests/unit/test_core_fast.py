"""Fast unit tests (< 2s): security, diagnostics, presets schema, cdp package imports, formula validation."""
from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / "scripts") not in sys.path:
    sys.path.insert(0, str(ROOT / "scripts"))


class FastUnitTests(unittest.TestCase):
    def test_cdp_modular_package_exports(self):
        import cdp
        from cdp.audit import build_compliance_report, check, run_all
        from cdp.citation import audit_file, check_gbt7714
        from cdp.formula import FormulaError, validate_latex
        from cdp.ooxml import change, extract_rules, merge_back, merge_front, validate_ooxml
        from cdp.presets import PRESETS, validate_preset_data
        from cdp.render import Report, find_win_office_com

        self.assertTrue(cdp.VERSION)
        self.assertTrue(callable(validate_ooxml))
        self.assertTrue(callable(extract_rules))
        self.assertTrue(callable(change))
        self.assertTrue(callable(merge_front))
        self.assertTrue(callable(merge_back))
        self.assertTrue(callable(validate_latex))
        self.assertTrue(callable(audit_file))
        self.assertTrue(callable(check_gbt7714))
        self.assertTrue(callable(check))
        self.assertTrue(callable(run_all))
        self.assertTrue(callable(build_compliance_report))
        self.assertTrue(callable(find_win_office_com))
        self.assertTrue(callable(validate_preset_data))
        self.assertIsNotNone(FormulaError)
        self.assertIsNotNone(Report)
        self.assertGreaterEqual(len(PRESETS), 8)

    def test_diagnostics_schema(self):
        from diagnostics import make_diagnostic

        d = make_diagnostic(ok=False, code="TEST_ERR", location="unit", message="bad input", fix_hint="fix it")
        self.assertEqual(set(d.keys()), {"ok", "code", "severity", "location", "message", "fix_hint"})
        self.assertFalse(d["ok"])

    def test_format_string_security_fuzz(self):
        from citation_tokens import _safe_format_binding

        self.assertEqual(_safe_format_binding("{:.2f}%", 98.123, "k"), "98.12%")
        self.assertEqual(_safe_format_binding("{:,d}", 1024, "k"), "1,024")
        for payload in (
            "{0.__class__}",
            "{0.__class__.__mro__}",
            "{0[0]}",
            "{:999999999}",
            "{0:999999999}",
            "{:.999f}",
            "{x}",
            "{}{}",
        ):
            with self.subTest(payload=payload):
                with self.assertRaises(ValueError):
                    _safe_format_binding(payload, 1.0, "k")

    def test_all_declarative_presets_validate(self):
        import presets

        loaded = presets.load_all_presets()
        self.assertGreaterEqual(len(loaded), 8)
        for pid, data in loaded.items():
            presets.validate_preset_data(data, source_name=f"{pid}.json")

    def test_doctor_filters_windows_store_stub(self):
        import doctor

        self.assertTrue(doctor._is_windows_store_stub(r"C:\Users\u\AppData\Local\Microsoft\WindowsApps\python3.exe"))
        self.assertFalse(doctor._is_windows_store_stub(r"C:\Python312\python.exe"))

    def test_runner_evidence_redaction(self):
        from runner import run_command_evidence

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            out = root / "run-evidence.json"
            res = run_command_evidence(
                [sys.executable, "-c", 'print("ok token=secret123 /Users/bob/doc.docx")'],
                cwd=root,
                output_path=out,
            )
            self.assertTrue(res["ok"])
            self.assertIn("[REDACTED]", res["stdout"])
            self.assertNotIn("secret123", res["stdout"])
            self.assertEqual(json.loads(out.read_text("utf-8"))["stdout_sha256"], res["stdout_sha256"])

    def test_phase3_formula_limits_mathbf_and_manuscript_stat_exemption(self):
        from docx.oxml import OxmlElement as E
        from lxml import etree
        import manuscript
        import native

        om1 = E('m:oMath')
        native.latex_to_omml(om1, r'\sum\nolimits_{i=1}^{n} \mathbf{\alpha}_i')
        xml1 = etree.tostring(om1, encoding='unicode')
        self.assertIn('subSup', xml1)
        self.assertIn('α', xml1)

        om2 = E('m:oMath')
        native.latex_to_omml(om2, r'\int\limits_{0}^{1} f(x) dx')
        self.assertIn('undOvr', etree.tostring(om2, encoding='unicode'))

        err_res = native.validate_latex(r'\alpha + \badcmd{x}')
        self.assertFalse(err_res['ok'])
        self.assertIsNotNone(err_res['error'].get('line'))

        with tempfile.TemporaryDirectory() as tmp:
            md = Path(tmp) / 'stat.md'
            md.write_text('# 实验\n实验组准确率显著提升（p < 0.01，见表1）。\n', encoding='utf-8')
            rep = manuscript.check_manuscript(md)
            self.assertEqual([x for x in rep['prose_flags'] if '显著' in str(x.get('match', ''))], [])
            self.assertIn('severity_breakdown', rep)

    def test_phase3_merge_dry_run(self):
        from docx import Document
        import template

        with tempfile.TemporaryDirectory() as tmp:
            tpl = Path(tmp) / 'tpl.docx'
            body = Path(tmp) / 'body.docx'
            d = Document()
            d.add_paragraph('封面标题')
            d.save(tpl)
            b = Document()
            b.add_paragraph('正文')
            b.save(body)
            rep = template.merge_dry_run(tpl, body, side='front')
            self.assertTrue(rep['ok'])
            self.assertTrue(rep['dry_run'])
            self.assertEqual(rep['elements_selected'], 1)

    def test_phase3_sqlite_readonly_data_binding(self):
        import sqlite3
        from citation_tokens import _load_data_bindings

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = root / 'bench.sqlite'
            conn = sqlite3.connect(db)
            conn.execute('CREATE TABLE metrics (name TEXT, score REAL)')
            conn.execute("INSERT INTO metrics VALUES ('acc', 0.9456)")
            conn.commit()
            conn.close()
            scalars, _, _ = _load_data_bindings(
                {'data_bindings': {'acc': {'file': 'bench.sqlite', 'query': "SELECT score FROM metrics WHERE name='acc'", 'format': '{:.2%}'}}},
                root,
            )
            self.assertEqual(scalars['acc'], '94.56%')
            with self.assertRaises(ValueError):
                _load_data_bindings(
                    {'data_bindings': {'bad': {'file': 'bench.sqlite', 'query': 'DROP TABLE metrics'}}},
                    root,
                )


if __name__ == "__main__":
    unittest.main()
