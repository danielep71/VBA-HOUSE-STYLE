"""Rebuild tests/fixtures/expected/ from the modules in tests/fixtures/modules/.

Run after a deliberate change to the checker, from any folder:
    python tests/fixtures/regenerate.py
then read `git diff tests/fixtures/expected` before committing: every changed
line must be a change you meant to make. tests/test_fixtures.py imports the
functions below, so the test and this script always agree on the format.
Standard library only.
"""
from __future__ import annotations

import contextlib
import importlib.util
import io
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
MODULES = HERE / "modules"
EXPECTED = HERE / "expected"
SKILL = HERE.parents[1] / "skills" / "vba-house-style"

spec = importlib.util.spec_from_file_location(
    "check_vba_style_fixtures", SKILL / "scripts" / "check_vba_style.py")
cvs = importlib.util.module_from_spec(spec)
spec.loader.exec_module(cvs)


def run_report(folder: Path, shown: str = "modules") -> tuple[int, str]:
    """Exit code and report text of the checker on a folder. The folder is
    shown as `shown` with forward slashes, so the text is the same on every
    machine and on Windows."""
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = cvs.main([str(folder)])
    text = out.getvalue().replace(str(folder), shown).replace("\\", "/")
    return code, text


def fixed_files() -> dict[str, bytes]:
    """The modules that --fix changes, with their bytes after the fix."""
    changed = {}
    for path in sorted(MODULES.iterdir()):
        raw = path.read_bytes()
        fixed = cvs.fix(raw)
        if fixed != raw:
            changed[path.name] = fixed
    return changed


def report_after_fix() -> tuple[int, str]:
    """Report of the checker on a copy of the modules after `--fix`."""
    with tempfile.TemporaryDirectory() as tmp:
        copy = Path(tmp) / "modules"
        copy.mkdir()
        for path in MODULES.iterdir():
            (copy / path.name).write_bytes(path.read_bytes())
        with contextlib.redirect_stdout(io.StringIO()):
            cvs.main(["--fix", str(copy)])
        return run_report(copy)


def main() -> None:
    EXPECTED.mkdir(exist_ok=True)
    fixed_dir = EXPECTED / "fixed"
    fixed_dir.mkdir(exist_ok=True)
    for old in fixed_dir.iterdir():
        old.unlink()
    _, text = run_report(MODULES)
    (EXPECTED / "report.txt").write_bytes(text.encode("latin-1"))
    for name, data in fixed_files().items():
        (fixed_dir / name).write_bytes(data)
    _, text = report_after_fix()
    (EXPECTED / "report_after_fix.txt").write_bytes(text.encode("latin-1"))
    print(f"wrote {EXPECTED}")


if __name__ == "__main__":
    main()
