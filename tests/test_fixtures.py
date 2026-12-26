"""Regression test: the checker on the invented modules in tests/fixtures/.

The modules are kept as files, and the checker output on them is stored in
tests/fixtures/expected/. A change to the checker that alters any finding makes
this test fail with a diff. After a deliberate change, run
`python tests/fixtures/regenerate.py` and read `git diff tests/fixtures/expected`.
See tests/fixtures/README.md.

Run from the repository root:
    python -m unittest discover -s tests
"""
from __future__ import annotations

import difflib
import importlib.util
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent / "fixtures"
spec = importlib.util.spec_from_file_location("fixtures_regenerate", HERE / "regenerate.py")
fx = importlib.util.module_from_spec(spec)
spec.loader.exec_module(fx)

CLEAN = ["C_Stack.cls", "M_Invoice.bas", "M_Strings.bas", "UF_Login.frm"]


def diff(expected: str, actual: str, name: str) -> str:
    lines = difflib.unified_diff(expected.splitlines(), actual.splitlines(),
                                 f"expected/{name}", "actual", lineterm="", n=1)
    return ("\nThe checker output changed. If this is deliberate, run "
            "`python tests/fixtures/regenerate.py` and review the diff.\n" + "\n".join(lines))


class FixtureTest(unittest.TestCase):
    def read_expected(self, name: str) -> str:
        return (fx.EXPECTED / name).read_bytes().decode("latin-1")

    def test_report_matches_expected(self) -> None:
        code, text = fx.run_report(fx.MODULES)
        self.assertEqual(code, 1)                           # the modules hold ERROR findings
        expected = self.read_expected("report.txt")
        if text != expected:
            self.fail(diff(expected, text, "report.txt"))

    def test_fix_gives_the_expected_bytes(self) -> None:
        stored = {p.name: p.read_bytes() for p in (fx.EXPECTED / "fixed").iterdir()}
        self.assertEqual(sorted(fx.fixed_files()), sorted(stored))
        for name, data in fx.fixed_files().items():
            with self.subTest(module=name):
                self.assertEqual(data, stored[name])

    def test_report_after_fix_matches_expected(self) -> None:
        code, text = fx.report_after_fix()
        expected = self.read_expected("report_after_fix.txt")
        if text != expected:
            self.fail(diff(expected, text, "report_after_fix.txt"))
        # --fix cannot add a missing Option Explicit or rename a module.
        self.assertEqual(code, 1)

    def test_clean_modules_have_no_finding(self) -> None:
        _, text = fx.run_report(fx.MODULES)
        for name in CLEAN:
            with self.subTest(module=name):
                self.assertTrue((fx.MODULES / name).is_file())
                self.assertNotIn(name, text)

    def test_every_other_module_has_a_finding(self) -> None:
        _, text = fx.run_report(fx.MODULES)
        for path in sorted(fx.MODULES.iterdir()):
            if path.name not in CLEAN:
                with self.subTest(module=path.name):
                    self.assertIn(path.name, text)

    def test_fixtures_are_invented(self) -> None:
        # The author in every header is the placeholder name used by the examples.
        for path in sorted(fx.MODULES.iterdir()):
            raw = path.read_bytes().decode("latin-1")
            for line in raw.splitlines():
                if line.startswith("' Author:"):
                    with self.subTest(module=path.name):
                        self.assertEqual(line, "' Author: Jane Doe")

    def test_fixtures_are_not_in_the_plugin(self) -> None:
        text = (HERE.parents[1] / "tools" / "build_plugin.py").read_text(encoding="utf-8")
        self.assertNotIn("fixtures", text)


if __name__ == "__main__":
    unittest.main()
