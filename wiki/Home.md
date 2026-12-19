<div align="center">

# 🎨 VBA-HOUSE-STYLE wiki

**One skill, one style: exported VBA that reads the same in every repository.**

[![Release](https://img.shields.io/github/v/release/danielep71/VBA-HOUSE-STYLE?style=for-the-badge&logo=github&label=release&color=6f42c1)](https://github.com/danielep71/VBA-HOUSE-STYLE/releases/latest)
[![CI](https://img.shields.io/github/actions/workflow/status/danielep71/VBA-HOUSE-STYLE/ci.yml?branch=main&style=for-the-badge&logo=githubactions&logoColor=white&label=CI)](https://github.com/danielep71/VBA-HOUSE-STYLE/actions/workflows/ci.yml)
[![VBA](https://img.shields.io/badge/VBA-.bas%20%C2%B7%20.cls%20%C2%B7%20.frm-217346?style=for-the-badge)](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/references/M_Example.bas)
[![Python](https://img.shields.io/badge/python-3.9%2B%20%C2%B7%20stdlib%20only-3776AB?style=for-the-badge&logo=python&logoColor=white)](Checker)
[![License](https://img.shields.io/github/license/danielep71/VBA-HOUSE-STYLE?style=for-the-badge&color=2ea44f)](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/LICENSE)

</div>

---

## 👋 What this is

A Claude plugin for anyone who keeps exported VBA (`.bas`, `.cls`, `.frm`)
under version control. It has two parts:

| | Part | What it does |
|---|---|---|
| 📘 | **The skill** ([`SKILL.md`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/SKILL.md)) | Tells Claude how to format, write and review VBA in one fixed house style, without changing behavior |
| 🔍 | **The checker** ([`check_vba_style.py`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/scripts/check_vba_style.py)) | A standalone Python script that reports what breaks the style, on your PC or in CI, with or without Claude |

The rules themselves live in `SKILL.md`, and the worked example in
[`M_Example.bas`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/references/M_Example.bas).
This wiki holds the longer guides that do not fit in the
[README](https://github.com/danielep71/VBA-HOUSE-STYLE#readme).

## 🗺️ Pages

| | Page | Read it when you want to |
|---|---|---|
| 📦 | [Installation](Installation) | add the plugin on claude.ai, upload the ZIP, or copy the skill locally |
| 🔄 | [Before and after](Before-and-after) | see a messy routine and the same routine in the house style |
| 🔍 | [Checker](Checker) | run the checker: options, output, exit codes, `--fix`, suppression |
| ⚙️ | [CI integration](CI-integration) | check a VBA repository on every pull request, and adopt the style on legacy code |
| ❓ | [FAQ](FAQ) | understand a finding and fix it |
| 🚀 | [Release process](Release-process) | publish a new version (maintainers) |

## ⚡ In three steps

1. 📦 [Install](Installation) the plugin on claude.ai.
2. 💬 Ask Claude: *"Format `src\M_Report.bas` in the VBA house style"*. The
   skill reads the file, runs the checker, reformats without changing
   behavior and tells you what changed.
3. ✅ Check the result yourself with the [checker](Checker), or let
   [CI](CI-integration) do it on every pull request.

## 🧭 The style in one table

| | Rule | In short |
|---|---|---|
| 📏 | **Banners** | `'` plus 79 dashes, exactly 80 characters |
| 🧾 | **Nine-field header** | `PURPOSE` · `WHY THIS EXISTS` · `INPUTS` · `RETURNS` · `BEHAVIOR` · `ERROR POLICY` · `DEPENDENCIES` · `NOTES` · `UPDATED`; procedures end with `' Author: <name>` and `' Updated: YYYY-MM-DD` instead of `UPDATED` |
| 🧱 | **Body sections** | `DECLARE` → `INITIALIZE` → task sections → `EXIT PROCEDURE` → `ERROR HANDLER` |
| 🧯 | **Error handling** | capture `Err` first, raise with `PROC_NAME` as the source, set local objects to `Nothing` |
| ↘️ | **Two-level indent** | intent comment at 4 spaces, code at 8, 4 more per block |
| 📐 | **Aligned declarations** | `As` and the trailing `'comment` in fixed columns |
| 🔤 | **No `VBA.`** | write `Len`, not `VBA.Len`; keep `VBA.` only where a project name collides with a library function |
| ↩️ | **CRLF, no tabs** | no trailing whitespace; the `.frm` designer block is left alone |
| 🛡️ | **Behavior preserving** | formatting never renames public members, changes signatures or alters logic |

See [Before and after](Before-and-after) for all of them on one routine.

## 🔗 Links

- 📄 [README](https://github.com/danielep71/VBA-HOUSE-STYLE#readme)
- 📘 [`SKILL.md`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/SKILL.md) and its [rule table](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/SKILL.md#rule-ids-and-suppression)
- 🏷️ [Latest release](https://github.com/danielep71/VBA-HOUSE-STYLE/releases/latest)
- 📝 [Changelog](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/CHANGELOG.md)
- 🐞 [Issues](https://github.com/danielep71/VBA-HOUSE-STYLE/issues)
