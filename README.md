<div align="center">

# 🎨 VBA-HOUSE-STYLE

<img src="assets/readme-banner.jpg" alt="VBA House Style — aligned VBA declarations in M_Example.bas" width="100%">

**One skill, one style: exported VBA that reads the same in every repository.**

[![Plugin](https://img.shields.io/badge/plugin-v2.1.2-6f42c1?style=for-the-badge)](.claude-plugin/plugin.json)
[![VBA](https://img.shields.io/badge/VBA-.bas%20%C2%B7%20.cls%20%C2%B7%20.frm-217346?style=for-the-badge)](skills/vba-house-style/references/M_Example.bas)
[![Python](https://img.shields.io/badge/python-3.9%2B%20%C2%B7%20stdlib%20only-3776AB?style=for-the-badge&logo=python&logoColor=white)](skills/vba-house-style/scripts/check_vba_style.py)
[![EOL](https://img.shields.io/badge/line%20endings-CRLF-555555?style=for-the-badge)](.gitattributes)
[![License](https://img.shields.io/badge/license-MIT-2ea44f?style=for-the-badge)](LICENSE)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-HOUSE-STYLE%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=for-the-badge&label=clones)](docs/TRAFFIC.md)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-HOUSE-STYLE%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=for-the-badge&label=visitors%20(14d))](docs/TRAFFIC.md)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-HOUSE-STYLE%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=for-the-badge&label=visits)](docs/TRAFFIC.md)

[⚡ Quick start](#-quick-start) ·
[✨ Features](#-features) ·
[🔍 Checker](#-the-checker) ·
[📦 Install](#-install) ·
[📁 Layout](#-layout) ·
[🚀 Release](#-release-a-new-version) ·
[📚 Wiki](https://github.com/danielep71/VBA-HOUSE-STYLE/wiki) ·
[📝 Changelog](CHANGELOG.md) ·
[🏷️ Issue labels](docs/ISSUE_LABELS.md) ·
[📈 Traffic](docs/TRAFFIC.md)

</div>

---

A Claude plugin for anyone who keeps exported VBA (`.bas`, `.cls`, `.frm`)
under version control. It has two parts:

- the **skill** ([`SKILL.md`](skills/vba-house-style/SKILL.md)), which tells
  Claude how to format, write and review VBA in one fixed house style;
- the **checker** ([`check_vba_style.py`](skills/vba-house-style/scripts/check_vba_style.py)),
  a standalone Python script that reports what breaks the style, locally or
  in CI, with or without Claude.

Longer guides are in the [wiki](https://github.com/danielep71/VBA-HOUSE-STYLE/wiki): a routine before and after
formatting, the checker in detail, CI setup, adopting the style on legacy
code, and a FAQ.

## ⚡ Quick start

1. Add the plugin on claude.ai (see [Install](#-install)).
2. Ask Claude, for example: *"Format `src\M_Report.bas` in the VBA house
   style"*. The skill reads the file, runs the checker, reformats without
   changing behavior and summarizes what changed.
3. Check the result yourself, from a clone of this repository:

   ```powershell
   python skills\vba-house-style\scripts\check_vba_style.py src\
   ```

## ✨ Features

| | Rule | In short |
|---|---|---|
| 📏 | **Banners** | Every banner is exactly 80 characters: `'` plus 79 dashes; procedure titles UPPERCASE and centered, section labels UPPERCASE |
| 🧾 | **Nine-field header** | `PURPOSE` · `WHY THIS EXISTS` · `INPUTS` · `RETURNS` · `BEHAVIOR` · `ERROR POLICY` · `DEPENDENCIES` · `NOTES` · `UPDATED`; a procedure header ends with `' Author: <name>` and `' Updated: YYYY-MM-DD` instead of `UPDATED`; a `Private` procedure of at most 15 code lines may use a compact `PURPOSE` + Author + Updated header, and a `Public` or `Friend` one of at most 5 code lines a reduced `PURPOSE` · `INPUTS` · `RETURNS` · `ERROR POLICY` · Author · Updated header; the date must be real and `INPUTS` must match the signature |
| 🧱 | **Body sections** | `DECLARE` → `INITIALIZE` → task sections → `EXIT PROCEDURE` → `ERROR HANDLER` |
| 🧯 | **Error handling** | The handler captures `Err` before anything else; `Err.Raise` names `PROC_NAME` as the source; local objects are set to `Nothing` on the way out |
| ↘️ | **Two-level indent** | One-line intent comment at 4 spaces, code at 8, 4 more per nested block; continuation lines 4 more than their statement |
| 📐 | **Aligned declarations** | `As` and the trailing `'comment` in fixed columns; explicit `Public` / `Private` / `Friend`; module constants in `UPPER_SNAKE_CASE` |
| 🔤 | **No `VBA.`** | Write `Len`, not `VBA.Len`; keep `VBA.` only where a project name collides with a library function. The checker accepts both |
| ↩️ | **CRLF, no tabs** | No trailing whitespace; the `.frm` designer block is never touched |
| 🛡️ | **Behavior preserving** | Formatting never renames public members, changes signatures or alters logic |

An excerpt from [`M_Example.bas`](skills/vba-house-style/references/M_Example.bas),
the complete worked example:

```vb
'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Example.M_Greeting_Build"

    Dim NormalizedName          As String       'Trimmed person name
    Dim ErrorNumber             As Long         'Captured error number

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a blank name
        If Len(NormalizedName) = 0 Then
            Err.Raise vbObjectError + EX_ERR_BLANK_NAME, PROC_NAME, _
                "PersonName cannot be blank"
        End If
```

## 🔍 The checker

Python 3.9 or later, standard library only. `PATH` is a `.bas` / `.cls` /
`.frm` file or a folder, searched recursively.

```powershell
python skills\vba-house-style\scripts\check_vba_style.py src\                  # report
python skills\vba-house-style\scripts\check_vba_style.py --fix src\            # normalize, then report
python skills\vba-house-style\scripts\check_vba_style.py --format github src\  # GitHub annotations
python skills\vba-house-style\scripts\check_vba_style.py --ignore LocalName,Align src\  # skip rules
python skills\vba-house-style\scripts\check_vba_style.py --max-line 100 src\   # line limit (0 = off)
```

| Exit code | Meaning |
|---|---|
| `0` | no ERROR finding (WARN findings may remain) |
| `1` | at least one ERROR finding |
| `2` | bad arguments: a path that does not exist, or an unknown or ERROR rule in `--ignore` |

Every finding names its rule, for example
`WARN  src\M_X.bas:12: [NextCounter] Next without the counter name`. There
are 51 rules: 7 ERROR, 44 WARN. In short:

| Level | Covers |
|---|---|
| ❌ **ERROR** | CRLF line endings and a final CRLF · `VB_Name` = file name · `Option Explicit` · no tabs · no trailing whitespace · banners of 80 characters |
| ⚠️ **WARN** | line length (`--max-line`, default 120; string contents and declaration comments not counted) · component and procedure headers (fields, order, indent, `UPDATED`, Author and Updated lines, `RETURNS`, `INPUTS`) · titles and section labels · blank lines between procedures and around banners, header and `End` · body sections (`PROC_NAME`, `On Error GoTo` in `INITIALIZE`, error label, order, clean exit) · error handler (`Err` captured first, `Err.Raise` source, objects set to `Nothing`) · indentation and continuation lines · declarations (alignment, constant and local names) · statements (`Next` counter, `:`, compare mode, `ByVal`/`ByRef` and `As`, `vbNullString`, `Case Else`, explicit scope) |

The full list, with what each rule reports, is in
[`SKILL.md`](skills/vba-house-style/SKILL.md#rule-ids-and-suppression).
WARN findings can be dropped everywhere with `--ignore RULE[,RULE...]`, or on
one code line with a trailing comment that ends in `style-ignore: RULE[, RULE]`;
ERROR findings never are.

`--fix` touches whitespace, line endings and the width of banner lines only,
never code, and skips the `.frm` designer block.

### In a GitHub Actions workflow

`--format github` prints each finding as an annotation (`::error` for ERROR,
`::warning` for WARN), so findings show on the lines of a pull request; the
`N error(s)` summary and the exit code are unchanged. A job step for a VBA
repository, with the checker pinned to a release of this one:

```yaml
- uses: actions/checkout@v7
- uses: actions/checkout@v7
  with:
    repository: danielep71/VBA-HOUSE-STYLE
    ref: v2.1.2
    path: .vba-house-style
- uses: actions/setup-python@v7
  with:
    python-version: "3.12"
- run: python .vba-house-style/skills/vba-house-style/scripts/check_vba_style.py --format github src
```

### Tests

Standard library only. CI runs these on Ubuntu and Windows; the worked example
must stay clean:

```powershell
python -m unittest discover -s tests
python skills\vba-house-style\scripts\check_vba_style.py skills\vba-house-style\references
python tools\release_check.py --self-test
```

The checker is also run on 14 invented modules in
[`tests/fixtures/`](tests/fixtures), and its output is compared with the stored
one; see [`tests/fixtures/README.md`](tests/fixtures/README.md) to change it
on purpose.

On Ubuntu, CI also self-tests the label scripts (Node 22) and builds the
plugin ZIP.

## 📦 Install

### ☁️ claude.ai (recommended)

**Customize > Plugins > Add > Add marketplace**, enter
`danielep71/VBA-HOUSE-STYLE` and turn on **Sync automatically**. Then open the
plugin `vba-house-style` and press **Add**: until then it is only listed, not
installed, and gets no updates. After each release, **Check for updates**
pulls the new version; a running session keeps the version it started with.

### 🗜️ Fallback: upload a ZIP

Download the ZIP attached to the latest
[GitHub Release](https://github.com/danielep71/VBA-HOUSE-STYLE/releases/latest),
or build it from a clone:

```powershell
python tools\build_plugin.py
```

It writes `dist\vba-house-style-plugin-<version>.zip` (the latest **CI** run
on `main` also has it as the artifact `vba-house-style-plugin`). Upload it
under **Plugins > Add > Upload plugin**.

### 💻 Local only

Without claude.ai, copy the skill folder into your user skills (needs Git):

```powershell
$src  = Join-Path $env:TEMP 'vba-house-style'
$dest = Join-Path $HOME '.claude\skills'
if (Test-Path $src) { Remove-Item $src -Recurse -Force }
git clone https://github.com/danielep71/VBA-HOUSE-STYLE.git $src
New-Item -ItemType Directory -Path $dest -Force | Out-Null
Remove-Item (Join-Path $dest 'vba-house-style') -Recurse -Force -ErrorAction SilentlyContinue
Copy-Item (Join-Path $src 'skills\vba-house-style') $dest -Recurse -Force
```

Run it again to update: it replaces the copied folder.

> [!WARNING]
> Install one way only: the claude.ai plugin already syncs to a signed-in
> local Claude Code, and two copies (marketplace, ZIP upload, or folder) would
> show up as two skills.

## 📁 Layout

```text
vba-house-style/
├── .claude-plugin/
│   ├── marketplace.json            🛒 lets claude.ai sync the plugin from this repo
│   └── plugin.json                 📦 name, version, description
├── .github/
│   ├── dependabot.yml              🤖 weekly updates of the pinned Actions
│   ├── labels.json                 🏷️ issue label catalogue
│   ├── scripts/                    🔄 label sync and drift scripts
│   └── workflows/                  ⚙️ CI, release, label sync, label drift, traffic
├── assets/
│   ├── readme-banner.jpg           🖼️ banner at the top of this file
│   └── social-preview.jpg          🖼️ social preview, uploaded in Settings
├── docs/
│   ├── ISSUE_LABELS.md             📋 how the labels are used
│   └── TRAFFIC.md                  📈 traffic history and the traffic App
├── skills/
│   └── vba-house-style/
│       ├── SKILL.md                📘 the rules and the workflow
│       ├── references/
│       │   └── M_Example.bas       🧪 a complete worked example
│       └── scripts/
│           └── check_vba_style.py  🔍 checker; --fix normalizes whitespace and banners only
├── tests/
│   ├── test_check_vba_style.py     🧪 checker tests
│   └── test_daily_traffic.py       🧪 traffic workflow tests
├── tools/
│   ├── build_plugin.py             🛠️ builds the uploadable ZIP
│   └── release_check.py            ✅ checks a tag against plugin.json and CHANGELOG
├── wiki/                           📚 source of the wiki pages, published by hand
├── .gitattributes                  ↩️ CRLF for .bas, .cls and .frm
├── CHANGELOG.md                    📝 what changed in each version
├── SECURITY.md                     🔐 how to report a vulnerability
└── LICENSE                         ⚖️ MIT
```

## 🧭 Status

The skill and the checker are feature-complete: the house style is fixed and
the rules cover it. The repository stays open and is not archived. Bug
reports and security reports are handled (see [SECURITY.md](SECURITY.md));
new rules are not planned. This is a one-person project, so replies are on a
best-effort basis.

## 🚀 Release a new version

For maintainers.

1. ✏️ Change the skill under `skills/vba-house-style/`.
2. 🔢 Raise `version` in `.claude-plugin/plugin.json` (for example 1.0.0 to
   1.0.1), the **plugin** badge at the top of this file and the `ref:` in the
   [workflow example](#in-a-github-actions-workflow) and in the wiki page
   [CI integration](wiki/CI-integration.md). The build stops if the badge and
   `plugin.json` differ; the release check stops if either `ref:` differs
   from the tag.
3. 📝 In `CHANGELOG.md`, move `[Unreleased]` under the new version with its
   date.
4. 🔀 Merge the task pull requests into `release/vX.Y.Z`, then integrate that
   branch into `main`.
5. 🏷️ Tag the merge commit on `main` and push the tag (the tag stays manual):

   ```powershell
   git switch main
   git pull
   git tag -a v1.0.1 -m "v1.0.1"
   git push origin v1.0.1
   ```

   The **Release** workflow checks that the tag names the version in
   `plugin.json` and that `CHANGELOG.md` has a dated `[1.0.1]` section, builds
   the ZIP and creates the GitHub Release `v1.0.1`, marked as latest, with
   that section as notes and the ZIP attached. If a check fails or the
   Release already exists, it stops and publishes nothing. To try it without
   publishing, run **Actions > Release > Run workflow** with the tag: the
   notes and the ZIP are uploaded as an artifact.
6. 🔄 On claude.ai, **Manage marketplaces > Check for updates** to pull the
   new version now; only a raised version reaches users.
7. 🆕 Open a new session: a running session keeps the version it started
   with.
8. 📚 If `wiki/` changed, publish it to the [wiki](https://github.com/danielep71/VBA-HOUSE-STYLE/wiki) (see
   [Release process](https://github.com/danielep71/VBA-HOUSE-STYLE/wiki/Release-process#-publish-the-wiki)).

---

<div align="center">
<sub>MIT licensed · see <a href="LICENSE">LICENSE</a></sub>
</div>
