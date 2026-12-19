"""Tests for tools/release_check.py and tools/build_plugin.py (stdlib only).

Both tools read the repository through their ROOT constant. The tests point
ROOT at a temporary folder, so the real files are never read or written. The
build test makes its own Git repository there and needs git on the PATH.

Run from the repository root:
    python -m unittest discover -s tests
"""
from __future__ import annotations

import contextlib
import importlib.util
import io
import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest import mock

TOOLS = Path(__file__).resolve().parents[1] / "tools"


def load(name: str):
    spec = importlib.util.spec_from_file_location(name, TOOLS / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


rc = load("release_check")
bp = load("build_plugin")

CHANGELOG = ("# Changelog\n\n## [Unreleased]\n\n- next\n\n"
             "## [1.2.0] - 2026-12-10\n\n### Added\n\n- thing\n\n"
             "## [1.1.0] - 2026-11-01\n\n- old\n")


def write(root: Path, rel: str, text: str | bytes) -> None:
    path = root / rel
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(text if isinstance(text, bytes) else text.encode("utf-8"))


class ReleaseCheckMainTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        write(self.root, ".claude-plugin/plugin.json",
              json.dumps({"name": "p", "version": "1.2.0"}))
        write(self.root, "CHANGELOG.md", CHANGELOG)
        write(self.root, "README.md", "    ref: v1.2.0\n")
        write(self.root, "wiki/CI-integration.md",
              "          ref: v1.2.0\n| `ref: v1.2.0` | a tag |\n")
        patch = mock.patch.object(rc, "ROOT", self.root)
        patch.start()
        self.addCleanup(patch.stop)
        self.addCleanup(self.tmp.cleanup)

    def run_main(self, *argv: str) -> tuple[int, str, str]:
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = rc.main(list(argv))
        return code, out.getvalue(), err.getvalue()

    def test_matching_tag_passes_and_writes_the_notes_with_lf(self) -> None:
        write(self.root, "CHANGELOG.md", CHANGELOG.replace("\n", "\r\n"))
        notes = self.root / "notes.md"
        code, out, err = self.run_main("--tag", "v1.2.0", "--notes", str(notes))
        self.assertEqual((code, err), (0, ""))
        self.assertTrue(out.startswith("release check ok: v1.2.0, CHANGELOG section of 1.2.0"))
        self.assertEqual(notes.read_bytes(), b"### Added\n\n- thing\n")    # LF, no CR

    def test_passes_without_the_notes_option(self) -> None:
        code, out, _ = self.run_main("--tag", "v1.2.0")
        self.assertEqual(code, 0)
        self.assertIn("release check ok", out)

    def test_each_failure_exits_1_with_the_reason_on_stderr(self) -> None:
        cases = {
            "tag that differs from plugin.json":
                (("--tag", "v1.3.0"), None, "does not match plugin.json version 1.2.0"),
            "undated CHANGELOG section":
                (("--tag", "v1.2.0"), ("CHANGELOG.md", "## [1.2.0]\n\n- thing\n"),
                 "is not dated"),
            "stale ref in the README":
                (("--tag", "v1.2.0"), ("README.md", "    ref: v1.1.0\n"),
                 "README.md names ref v1.1.0, expected v1.2.0"),
            "stale ref in the wiki":
                (("--tag", "v1.2.0"),
                 ("wiki/CI-integration.md", "          ref: v1.1.0\n"),
                 "wiki/CI-integration.md names ref v1.1.0, expected v1.2.0"),
        }
        for name, (argv, change, reason) in cases.items():
            with self.subTest(name):
                original = {rel: (self.root / rel).read_bytes()
                            for rel in ("CHANGELOG.md", "README.md", "wiki/CI-integration.md")}
                if change:
                    write(self.root, *change)
                notes = self.root / "notes.md"
                code, out, err = self.run_main(*argv, "--notes", str(notes))
                self.assertEqual((code, out), (1, ""))
                self.assertTrue(err.startswith("release check failed: "), err)
                self.assertIn(reason, err)
                self.assertFalse(notes.exists())                  # no notes for a failed check
                for rel, data in original.items():
                    write(self.root, rel, data)

    def test_missing_tag_is_a_usage_error(self) -> None:
        with contextlib.redirect_stderr(io.StringIO()) as err:
            with self.assertRaises(SystemExit) as cm:
                rc.main([])
        self.assertEqual(cm.exception.code, 2)
        self.assertIn("--tag is required", err.getvalue())

    def test_self_test_runs_through_main(self) -> None:
        code, out, _ = self.run_main("--self-test")
        self.assertEqual(code, 0)
        self.assertRegex(out, r"self-test: (\d+)/\1 passed")


@unittest.skipUnless(shutil.which("git"), "git is not on the PATH")
class BuildPluginTest(unittest.TestCase):
    NAME = "vba-house-style"
    EXAMPLE = b"Attribute VB_Name = \"M_Example\"\r\nOption Explicit\r\n"

    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        write(self.root, ".claude-plugin/plugin.json",
              json.dumps({"name": self.NAME, "version": "1.2.3"}))
        write(self.root, "README.md",
              "![plugin](https://img.shields.io/badge/plugin-v1.2.3-6f42c1)\n")
        write(self.root, "LICENSE", "MIT\n")
        write(self.root, "CHANGELOG.md", "# Changelog\n")
        write(self.root, f"skills/{self.NAME}/SKILL.md", f"---\nname: {self.NAME}\n---\nText\n")
        write(self.root, f"skills/{self.NAME}/references/M_Example.bas", self.EXAMPLE)
        write(self.root, f"skills/{self.NAME}/scripts/check.py", "print(1)\n")
        subprocess.run(["git", "init", "-q"], cwd=self.root, check=True)
        subprocess.run(["git", "add", "-A"], cwd=self.root, check=True)
        # Written after git add: present in the working tree, not tracked.
        write(self.root, f"skills/{self.NAME}/scratch.txt", "local notes\n")
        patch = mock.patch.object(bp, "ROOT", self.root)
        patch.start()
        self.addCleanup(patch.stop)
        self.addCleanup(self.tmp.cleanup)

    def run_main(self) -> tuple[int, str, str]:
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = bp.main()
        return code, out.getvalue(), err.getvalue()

    def zip_path(self) -> Path:
        return self.root / "dist" / f"{self.NAME}-plugin-1.2.3.zip"

    def test_zip_holds_the_tracked_plugin_files_under_one_folder(self) -> None:
        import zipfile
        code, out, err = self.run_main()
        self.assertEqual((code, err), (0, ""))
        self.assertIn("built dist/vba-house-style-plugin-1.2.3.zip (5 files)", out)
        with zipfile.ZipFile(self.zip_path()) as zf:
            names = sorted(zf.namelist())
            self.assertEqual(names, sorted(f"{self.NAME}/{rel}" for rel in (
                ".claude-plugin/plugin.json", "LICENSE",
                f"skills/{self.NAME}/SKILL.md",
                f"skills/{self.NAME}/references/M_Example.bas",
                f"skills/{self.NAME}/scripts/check.py")))
            self.assertFalse(any("\\" in n for n in names))
            self.assertFalse(any(n.endswith("scratch.txt") for n in names))    # untracked
            self.assertFalse(any(n.endswith(("README.md", "CHANGELOG.md")) for n in names))
            example = zf.read(f"{self.NAME}/skills/{self.NAME}/references/M_Example.bas")
            self.assertEqual(example, self.EXAMPLE)                            # CRLF kept
            self.assertEqual(zf.read(f"{self.NAME}/LICENSE"), b"MIT\n")

    def test_badge_that_differs_from_plugin_json_stops_the_build(self) -> None:
        write(self.root, "README.md",
              "![plugin](https://img.shields.io/badge/plugin-v1.2.2-6f42c1)\n")
        code, out, err = self.run_main()
        self.assertEqual((code, out), (1, ""))
        self.assertIn("README plugin badge is v1.2.2, plugin.json is 1.2.3", err)
        self.assertFalse((self.root / "dist").exists())

    def test_version_and_skill_name_are_checked(self) -> None:
        write(self.root, ".claude-plugin/plugin.json",
              json.dumps({"name": self.NAME, "version": "1.2"}))
        code, _, err = self.run_main()
        self.assertEqual(code, 1)
        self.assertIn("'1.2' is not MAJOR.MINOR.PATCH", err)
        write(self.root, ".claude-plugin/plugin.json",
              json.dumps({"name": self.NAME, "version": "1.2.3"}))
        write(self.root, f"skills/{self.NAME}/SKILL.md", "---\nname: other\n---\n")
        code, _, err = self.run_main()
        self.assertEqual(code, 1)
        self.assertIn(f"frontmatter name must be '{self.NAME}'", err)
        self.assertFalse((self.root / "dist").exists())


if __name__ == "__main__":
    unittest.main()
