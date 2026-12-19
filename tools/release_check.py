#!/usr/bin/env python3
"""Check a release tag against plugin.json and CHANGELOG.md, write the notes.

Usage:
    python tools/release_check.py --tag vX.Y.Z [--notes PATH]
    python tools/release_check.py --self-test

The tag must be vMAJOR.MINOR.PATCH and name the version in
.claude-plugin/plugin.json. CHANGELOG.md must hold exactly one section
"## [X.Y.Z] - YYYY-MM-DD" for that version, with a valid date and a
non-empty body; an undated "## [X.Y.Z]" heading fails. README.md and
wiki/CI-integration.md must each name the tag in their "ref: vX.Y.Z" lines.
With --notes, the section body (without its heading) is written to PATH as
the Release notes.
Exit code 0 when the checks pass, 1 when one fails, 2 on a usage error.
Standard library only.
"""
from __future__ import annotations

import argparse
import datetime
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TAG_RE = re.compile(r"v(\d+\.\d+\.\d+)")
HEADING_RE = re.compile(r"^## \[([^\]]+)\](.*)$")
DATED_RE = re.compile(r" - (\d{4}-\d{2}-\d{2})")
REF_RE = re.compile(r"\bref: (\S+)")
REF_FILES = ("README.md", "wiki/CI-integration.md")


class ReleaseError(Exception):
    """A check failed; the message says which."""


def version_from_tag(tag: str) -> str:
    """Return X.Y.Z from the tag vX.Y.Z."""
    match = TAG_RE.fullmatch(tag)
    if not match:
        raise ReleaseError(f"tag '{tag}' is not vMAJOR.MINOR.PATCH")
    return match.group(1)


def changelog_notes(text: str, version: str) -> str:
    """Return the body of the dated CHANGELOG section for version."""
    lines = text.replace("\r\n", "\n").split("\n")
    starts = [i for i, line in enumerate(lines)
              if (m := HEADING_RE.match(line)) and m.group(1) == version]
    if not starts:
        raise ReleaseError(f"CHANGELOG.md has no '## [{version}]' section")
    if len(starts) > 1:
        raise ReleaseError(f"CHANGELOG.md has {len(starts)} '## [{version}]' sections")
    start = starts[0]
    rest = HEADING_RE.match(lines[start]).group(2)
    dated = DATED_RE.fullmatch(rest)
    if not dated:
        raise ReleaseError(f"CHANGELOG.md section [{version}] is not dated "
                           f"('## [{version}] - YYYY-MM-DD')")
    try:
        datetime.date.fromisoformat(dated.group(1))
    except ValueError:
        raise ReleaseError(f"CHANGELOG.md section [{version}] has an invalid "
                           f"date '{dated.group(1)}'") from None
    end = next((i for i in range(start + 1, len(lines))
                if lines[i].startswith("## ")), len(lines))
    body = "\n".join(lines[start + 1:end]).strip()
    if not body:
        raise ReleaseError(f"CHANGELOG.md section [{version}] is empty")
    return body + "\n"


def check_refs(tag: str, files: dict[str, str]) -> None:
    """Every 'ref: <tag>' in the given files must name the tag."""
    for path, text in files.items():
        found = REF_RE.findall(text)
        if not found:
            raise ReleaseError(f"{path} has no 'ref: {tag}'")
        wrong = sorted({ref.strip("`") for ref in found} - {tag})
        if wrong:
            raise ReleaseError(f"{path} names ref {', '.join(wrong)}, "
                               f"expected {tag}")


def check(tag: str, plugin_json: str, changelog: str,
          refs: dict[str, str] | None = None) -> str:
    """Run every check; return the Release notes."""
    version = version_from_tag(tag)
    plugin_version = json.loads(plugin_json).get("version")
    if plugin_version != version:
        raise ReleaseError(f"tag {tag} does not match plugin.json version "
                           f"{plugin_version}")
    if refs is not None:
        check_refs(tag, refs)
    return changelog_notes(changelog, version)


def self_test() -> int:
    """Exercise the passing and failing paths on fixtures."""
    plugin = json.dumps({"name": "p", "version": "1.2.0"})
    refs_ok = {"README.md": "    ref: v1.2.0\n",
               "wiki/CI-integration.md":
                   "          ref: v1.2.0\n| `ref: v1.2.0` | a tag |\n"}
    good = ("# Changelog\n\n## [Unreleased]\n\n- next\n\n"
            "## [1.2.0] - 2026-12-10\n\n### Added\n\n- thing\n\n"
            "## [1.1.0] - 2026-11-01\n\n- old\n")
    passing = [
        ("notes of the tagged section", "v1.2.0", plugin, good,
         "### Added\n\n- thing\n"),
        ("last section, CRLF", "v1.2.0", plugin,
         "## [1.2.0] - 2026-12-10\r\n\r\n- last\r\n", "- last\n"),
        ("refs naming the tag", "v1.2.0", plugin, good,
         "### Added\n\n- thing\n", refs_ok),
    ]
    failing = [
        ("tag without v", "1.2.0", plugin, good, "not vMAJOR"),
        ("tag with suffix", "v1.2.0-rc1", plugin, good, "not vMAJOR"),
        ("tag not matching plugin.json", "v1.3.0", plugin, good,
         "does not match plugin.json version 1.2.0"),
        ("missing section", "v1.2.0", plugin,
         "## [1.1.0] - 2026-11-01\n\n- old\n", "has no '## [1.2.0]'"),
        ("undated section", "v1.2.0", plugin,
         "## [1.2.0]\n\n- thing\n", "is not dated"),
        ("text after the date", "v1.2.0", plugin,
         "## [1.2.0] - 2026-12-10 draft\n\n- thing\n", "is not dated"),
        ("invalid date", "v1.2.0", plugin,
         "## [1.2.0] - 2026-02-30\n\n- thing\n", "invalid date"),
        ("empty section", "v1.2.0", plugin,
         "## [1.2.0] - 2026-12-10\n\n## [1.1.0] - 2026-11-01\n- old\n",
         "is empty"),
        ("duplicate section", "v1.2.0", plugin,
         "## [1.2.0] - 2026-12-10\n- a\n## [1.2.0] - 2026-12-11\n- b\n",
         "2 '## [1.2.0]' sections"),
        ("README ref of the previous tag", "v1.2.0", plugin, good,
         "README.md names ref v1.1.0, expected v1.2.0",
         {**refs_ok, "README.md": "    ref: v1.1.0\n"}),
        ("wiki ref of the previous tag", "v1.2.0", plugin, good,
         "wiki/CI-integration.md names ref v1.1.0, expected v1.2.0",
         {**refs_ok, "wiki/CI-integration.md":
          "          ref: v1.1.0\n| `ref: v1.1.0` | a tag |\n"}),
        ("one wiki ref out of date", "v1.2.0", plugin, good,
         "wiki/CI-integration.md names ref v1.1.0, expected v1.2.0",
         {**refs_ok, "wiki/CI-integration.md":
          "          ref: v1.2.0\n| `ref: v1.1.0` | a tag |\n"}),
        ("file without a ref", "v1.2.0", plugin, good,
         "README.md has no 'ref: v1.2.0'", {**refs_ok, "README.md": "text\n"}),
    ]
    failures = 0
    for name, tag, pj, text, expected, *rest in passing:
        try:
            notes = check(tag, pj, text, *rest)
            ok = notes == expected
            detail = repr(notes)
        except ReleaseError as exc:
            ok, detail = False, str(exc)
        failures += not ok
        print(f"{'ok  ' if ok else 'FAIL'} pass: {name}" + ("" if ok else f": {detail}"))
    for name, tag, pj, text, expected, *rest in failing:
        try:
            check(tag, pj, text, *rest)
            ok, detail = False, "no error raised"
        except ReleaseError as exc:
            ok, detail = expected in str(exc), str(exc)
        failures += not ok
        print(f"{'ok  ' if ok else 'FAIL'} fail: {name}" + ("" if ok else f": {detail}"))
    total = len(passing) + len(failing)
    print(f"self-test: {total - failures}/{total} passed")
    return 1 if failures else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("--tag", help="release tag, for example v1.8.0")
    parser.add_argument("--notes", type=Path, help="write the Release notes here")
    parser.add_argument("--self-test", action="store_true", help="run the self-tests")
    args = parser.parse_args(argv)
    if args.self_test:
        return self_test()
    if not args.tag:
        parser.error("--tag is required")
    try:
        notes = check(args.tag,
                      (ROOT / ".claude-plugin/plugin.json").read_text(encoding="utf-8"),
                      (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"),
                      {path: (ROOT / path).read_text(encoding="utf-8")
                       for path in REF_FILES})
    except ReleaseError as exc:
        print(f"release check failed: {exc}", file=sys.stderr)
        return 1
    if args.notes:
        # Path.write_text(newline=) exists only from Python 3.10.
        with args.notes.open("w", encoding="utf-8", newline="\n") as fh:
            fh.write(notes)
    print(f"release check ok: {args.tag}, CHANGELOG section of "
          f"{version_from_tag(args.tag)} ({len(notes.splitlines())} lines)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
