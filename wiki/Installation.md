# 📦 Installation

[![claude.ai](https://img.shields.io/badge/claude.ai-marketplace-D97757?style=for-the-badge)](#-claudeai-marketplace-recommended)
[![ZIP](https://img.shields.io/badge/fallback-ZIP%20upload-555555?style=for-the-badge)](#-fallback-upload-the-zip)
[![Local](https://img.shields.io/badge/local-skill%20folder-217346?style=for-the-badge)](#-local-only-copy-the-skill-folder)

Pick **one** way. The claude.ai plugin already syncs to a signed-in Claude
Code on your PC, and two copies (marketplace, ZIP upload or folder) show up
as two skills.

| | Way | Updates | Needs |
|---|---|---|---|
| 🌐 | claude.ai marketplace | automatic, after **Check for updates** | a claude.ai account |
| 📥 | ZIP upload | by hand, one ZIP per release | a claude.ai account |
| 💻 | Local folder | by hand, re-run the copy | Claude Code and Git on your PC |

---

## 🌐 claude.ai marketplace (recommended)

1. **Customize > Plugins > Add > Add marketplace**.
2. Enter `danielep71/VBA-HOUSE-STYLE` and turn on **Sync automatically**.
3. Open the plugin `vba-house-style` and press **Add**.

> ⚠️ **Step 3 matters.** Until you press **Add**, the plugin is only listed,
> not installed, and gets no updates.

**After a release:** **Manage marketplaces > Check for updates** pulls the new
version. Only a raised version number reaches you, and a running session
keeps the version it started with, so open a new session.

## 📥 Fallback: upload the ZIP

1. Download `vba-house-style-plugin-<version>.zip` from the
   [latest release](https://github.com/danielep71/VBA-HOUSE-STYLE/releases/latest).
2. Upload it under **Plugins > Add > Upload plugin**.

Or build the same ZIP from a clone (Python 3.9 or later):

```powershell
git clone https://github.com/danielep71/VBA-HOUSE-STYLE.git
Set-Location VBA-HOUSE-STYLE
python tools\build_plugin.py
```

It writes `dist\vba-house-style-plugin-<version>.zip` and stops if the
version in `.claude-plugin\plugin.json` differs from the badge in the README.

## 💻 Local only: copy the skill folder

Without claude.ai, copy the skill into your user skills. Windows PowerShell,
no admin rights needed:

```powershell
$src  = Join-Path $env:TEMP 'vba-house-style'
$dest = Join-Path $HOME '.claude\skills'
if (Test-Path $src) { Remove-Item $src -Recurse -Force }
git clone https://github.com/danielep71/VBA-HOUSE-STYLE.git $src
New-Item -ItemType Directory -Path $dest -Force | Out-Null
Remove-Item (Join-Path $dest 'vba-house-style') -Recurse -Force -ErrorAction SilentlyContinue
Copy-Item (Join-Path $src 'skills\vba-house-style') $dest -Recurse -Force
```

Check it:

```powershell
Get-ChildItem (Join-Path $HOME '.claude\skills\vba-house-style') -Recurse -File | Select-Object FullName
```

You should see `SKILL.md`, `references\M_Example.bas` and
`scripts\check_vba_style.py`. To update, run the copy again: it replaces the
folder.

## ✅ Is it working?

Open a new session and ask *"Which VBA style rules do you follow?"* or give
Claude a `.bas` file to format. The skill answers with the house style and,
where it can run Python, runs the checker on the file.

| Symptom | Cause | Fix |
|---|---|---|
| 👯 The skill shows up twice | installed two ways | keep one, remove the others |
| 🕰️ An old version answers | session started before the update | open a new session |
| 🙈 Listed but never used | marketplace added, plugin not **Add**ed | open the plugin and press **Add** |

---

⬅️ [Home](Home) · ➡️ [Before and after](Before-and-after)
