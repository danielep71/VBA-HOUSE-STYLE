# 🚀 Release process

[![Release workflow](https://img.shields.io/github/actions/workflow/status/danielep71/VBA-HOUSE-STYLE/release.yml?style=for-the-badge&logo=githubactions&logoColor=white&label=release)](https://github.com/danielep71/VBA-HOUSE-STYLE/actions/workflows/release.yml)
[![Latest](https://img.shields.io/github/v/release/danielep71/VBA-HOUSE-STYLE?style=for-the-badge&logo=github&label=latest&color=6f42c1)](https://github.com/danielep71/VBA-HOUSE-STYLE/releases/latest)
[![Audience](https://img.shields.io/badge/for-maintainers-555555?style=for-the-badge)](#-the-flow)

How a new version goes from the task pull requests to the GitHub Release and
to claude.ai. For maintainers; users only need
[Installation](Installation). The short version is in the
[README](https://github.com/danielep71/VBA-HOUSE-STYLE#readme).

---

## 🧭 The flow

```mermaid
flowchart LR
    T["🧩 task PRs"] -->|squash| R["🌿 release/vX.Y.Z"]
    R -->|integration PR| M["🏠 main"]
    M -->|"🏷️ git tag vX.Y.Z"| W["⚙️ Release workflow"]
    W --> G["📦 GitHub Release + ZIP"]
    M --> C["☁️ claude.ai: Check for updates"]
```

| | Branch or object | Role |
|---|---|---|
| 🧩 | `fix/<issue>-<slug>`, `docs/<slug>` | one issue each; a pull request squashed into the release branch |
| 🌿 | `release/vX.Y.Z` | collects the tasks of one milestone |
| 🏠 | `main` | what claude.ai syncs; changed only through the integration pull request |
| 🏷️ | tag `vX.Y.Z` | pushed by hand on the merge commit; starts the Release workflow |

## ✅ Before the integration pull request

- [ ] Every issue of the milestone is closed.
- [ ] `version` in `.claude-plugin/plugin.json` is raised (for example `2.1.0`
      to `2.1.1`).
- [ ] The **plugin** badge at the top of the README shows the same version:
      `tools/build_plugin.py` stops if the two differ.
- [ ] The `ref:` in the README's workflow example and in
      [CI integration](CI-integration#-the-workflow) names the new tag:
      `tools/release_check.py` stops if either differs.
- [ ] `CHANGELOG.md`: `[Unreleased]` becomes `## [X.Y.Z] - YYYY-MM-DD`
      (Europe/Rome date), with a non-empty body.
- [ ] CI is green on the final head of the release branch.

Check the tag before pushing it, from a clone of the release branch (replace
`X.Y.Z` with the new version, here and below):

```powershell
python tools\release_check.py --tag vX.Y.Z
```

It prints `release check ok: ...`, or `release check failed: ...` with the
reason and exit code `1`.

## 🏷️ Tag and publish

After the integration pull request is merged into `main`:

```powershell
git switch main
git pull
git tag -a vX.Y.Z -m "Release X.Y.Z"
git push origin vX.Y.Z
```

The **Release** workflow then runs two jobs:

| Job | Permissions | Does |
|---|---|---|
| 🔎 `prepare` | `contents: read` | self-tests `release_check.py`; checks that the tag is `vX.Y.Z`, equals the `plugin.json` version, has exactly one dated, non-empty `CHANGELOG.md` section, and is the `ref:` named in `README.md` and `wiki/CI-integration.md`; writes that section as the notes; builds the ZIP; uploads notes and ZIP as an artifact |
| 📦 `publish` | `contents: write` | only on a tag push: stops if a Release for the tag already exists (drafts included), then creates the Release, marked as latest, with the notes and the ZIP attached |

If any check fails, nothing is published: fix the cause, delete the tag
(`git push origin :refs/tags/vX.Y.Z` and `git tag -d vX.Y.Z`) and tag again.
If the repository has a tag ruleset that restricts deletions, deleting the tag
needs the admin bypass: do it as a repository admin.

## 🧪 Dry run

To try a tag without publishing: **Actions > Release > Run workflow**, enter
the tag (for example `vX.Y.Z`). Only `prepare` runs; download the artifact
`release-vX.Y.Z` to read the notes and inspect the ZIP. A pull request that
changes `release.yml`, `tools/release_check.py`, `plugin.json`,
`CHANGELOG.md`, `README.md` or `wiki/CI-integration.md` runs the same dry run
on the version in `plugin.json`, so the "Prepare release" pull request gets
one.

## ☁️ After the Release

1. On claude.ai, **Manage marketplaces > Check for updates** pulls the new
   version now. Only a raised version reaches users.
2. Open a new session: a running session keeps the version it started with.
3. Check the [Releases page](https://github.com/danielep71/VBA-HOUSE-STYLE/releases):
   the new Release is **Latest** and has the ZIP attached.

## 📚 Publish the wiki

The wiki pages live in [`wiki/`](https://github.com/danielep71/VBA-HOUSE-STYLE/tree/main/wiki)
and change through pull requests like everything else. The wiki itself is a
separate Git repository, so publish by hand when `wiki/` changed. From a
clone of this repository, on `main`:

```powershell
git switch main
git pull
$wiki = Join-Path $env:TEMP 'VBA-HOUSE-STYLE.wiki'
if (Test-Path $wiki) { Remove-Item $wiki -Recurse -Force }
git clone https://github.com/danielep71/VBA-HOUSE-STYLE.wiki.git $wiki
Copy-Item .\wiki\*.md $wiki -Force
Set-Location $wiki
git add -A
git status
git commit -m "Publish the wiki pages"
git push
```

`git status` shows what changes; if it shows nothing, there is nothing to
publish. Edit the pages in `wiki/`, never on the wiki site: the next
publication overwrites edits made there.

## 🤖 Keeping the Actions current

Every Action in the workflows is pinned to a commit SHA, with the version in
a comment. Dependabot
([`dependabot.yml`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/.github/dependabot.yml))
opens one grouped pull request a week, labelled `ci`, when a pinned Action
has a new version. Review it like any other pull request.

---

⬅️ [FAQ](FAQ) · 🏠 [Home](Home)
