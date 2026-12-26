# ⚙️ CI integration

[![GitHub Actions](https://img.shields.io/badge/GitHub%20Actions-ready-2088FF?style=for-the-badge&logo=githubactions&logoColor=white)](#-the-workflow)
[![Annotations](https://img.shields.io/badge/findings-on%20the%20PR%20lines-8250DF?style=for-the-badge)](#-what-you-see-on-a-pull-request)
[![Legacy](https://img.shields.io/badge/legacy%20code-one%20rule%20at%20a%20time-E3B341?style=for-the-badge)](#-adopting-the-style-on-legacy-code)

Run the [checker](Checker) on every pull request of a VBA repository. The
findings show on the lines they name, and an ERROR fails the check.

---

## 🧱 Before you start: line endings

The checker wants CRLF, the line ending the VBE writes. Git may store and
check out LF, and the CI runner then sees LF in every file. Tell Git to keep
CRLF for VBA files with a `.gitattributes` at the root of the VBA repository:

```gitattributes
*.bas text eol=crlf
*.cls text eol=crlf
*.frm text eol=crlf
*.frx binary
```

After adding it, refresh the files already committed once:

```powershell
git add --renormalize .
git commit -m "Store VBA files with CRLF line endings"
```

## 📄 The workflow

Save as `.github/workflows/vba-style.yml` in the VBA repository. It checks
out your code, then this repository at a release tag, and runs the checker on
`src` (change the path to where your exported files are).

```yaml
name: VBA style

on:
  pull_request:
  push:
    branches: [main]

permissions:
  contents: read

jobs:
  style:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v7
        with:
          persist-credentials: false

      - uses: actions/checkout@v7
        with:
          repository: danielep71/VBA-HOUSE-STYLE
          ref: v2.1.2
          path: .vba-house-style
          persist-credentials: false

      - uses: actions/setup-python@v7
        with:
          python-version: "3.12"

      - name: Check the VBA house style
        run: python .vba-house-style/skills/vba-house-style/scripts/check_vba_style.py --format github src
```

| | Choice | Why |
|---|---|---|
| 📌 | `ref: v2.1.2` | a release tag: the rules do not change under you; raise it on purpose |
| 🔒 | `permissions: contents: read` | the job only reads |
| 🔑 | `persist-credentials: false` | no token is left in the checkout |
| 🐍 | `python-version: "3.12"` | any 3.9 or later works |

> 💡 **Pin harder.** For a supply-chain-safe setup, pin each Action to a
> commit SHA (`actions/checkout@<sha> # v7.0.1`) and let Dependabot raise
> it, as this repository does in its own
> [`ci.yml`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/.github/workflows/ci.yml)
> and [`dependabot.yml`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/.github/dependabot.yml).

## 👀 What you see on a pull request

- ❌ Each ERROR becomes an error annotation on its line, and the check fails.
- ⚠️ Each WARN becomes a warning annotation, and the check stays green.
- 🏷️ The annotation title is `vba-house-style/<Rule>`, for example
  `vba-house-style/NextCounter`.
- 📋 The job log ends with `N error(s)`.

## 🚨 Fail on warnings too

The checker exits `1` only on ERROR findings (and `2` for bad arguments, such as
a path that does not exist, so a typo in the folder name fails the job). To fail
the job on any finding, replace the last step with this one. `shell: bash`
matters: it turns on `pipefail`, so an ERROR still fails the step through the
pipe.

```yaml
      - name: Check the VBA house style (warnings fail)
        shell: bash
        run: |
          python .vba-house-style/skills/vba-house-style/scripts/check_vba_style.py --format github src | tee findings.txt
          if grep -q '^::warning' findings.txt; then
            echo "::error::VBA style warnings found"
            exit 1
          fi
```

## 🎯 Check only the files a pull request changes

On a large legacy repository you may want to hold new and edited files to the
style without touching the rest. Replace the checkout of your code and the
last step with these:

```yaml
      - uses: actions/checkout@v7
        with:
          fetch-depth: 0
          persist-credentials: false

      # ... the checkout of VBA-HOUSE-STYLE and setup-python as above ...

      - name: Check the changed VBA files
        if: github.event_name == 'pull_request'
        shell: bash
        env:
          BASE_REF: ${{ github.base_ref }}
        run: |
          mapfile -d '' -t files < <(git diff -z --name-only --diff-filter=ACMR "origin/$BASE_REF...HEAD" -- '*.bas' '*.cls' '*.frm')
          if [ ${#files[@]} -eq 0 ]; then echo "No VBA file changed"; exit 0; fi
          python .vba-house-style/skills/vba-house-style/scripts/check_vba_style.py --format github "${files[@]}"
```

- `fetch-depth: 0` fetches the base branch, so `git diff` can compare.
- The base branch name goes through `env`, never straight into the script.
- `-z` and `mapfile -d ''` keep file names as they are: without them Git
  quotes a name with accents (`M_Résumé.bas`) and the checker skips it.
- With no VBA file changed, the step passes without calling the checker,
  which needs at least one path.

## 🐢 Adopting the style on legacy code

A legacy project can show hundreds of warnings on the first run. Take them
one rule at a time, so that every pull request stays small and reviewable.

### 1️⃣ Normalize the whitespace

```powershell
$check = '.vba-house-style\skills\vba-house-style\scripts\check_vba_style.py'
python $check --fix src\
git diff --stat
git commit -am "Normalize VBA whitespace, line endings and banners"
```

`--fix` changes no code ([what it touches](Checker#---fix)): whitespace, line
endings and the width of banner lines.

### 2️⃣ Clear the ERROR findings

ERROR findings cannot be ignored, so the CI step stays red until they are
gone. After `--fix`, what is left needs a person:

| Rule | Fix |
|---|---|
| `Tab` | a tab inside a line: replace it with spaces |
| `VbName` | make `Attribute VB_Name` and the file name agree (rename the file, not the component, unless you mean to) |
| `OptionExplicit` | add `Option Explicit`, then declare what the compiler finds undeclared |
| `BannerWidth` | a banner that `--fix` left alone (mixed `-` and `=`): make it `'` plus 79 dashes |

### 3️⃣ Take a baseline

Count the warnings by rule:

```powershell
python $check src\ |
    Select-String '^WARN .*\[(\w+)\]' |
    ForEach-Object { $_.Matches[0].Groups[1].Value } |
    Group-Object | Sort-Object Count -Descending |
    ForEach-Object { '{0,4}  {1}' -f $_.Count, $_.Name }
```

```text
   4  LocalName
   3  ParamByVal
   1  CompareMode
   ...
```

Turn the rules that fire today into an `--ignore` list:

```powershell
$rules = (python $check src\ |
    Select-String '^WARN .*\[(\w+)\]' |
    ForEach-Object { $_.Matches[0].Groups[1].Value } |
    Sort-Object -Unique) -join ','
$rules
```

Put that list in the workflow, in the step that
[fails on warnings too](#-fail-on-warnings-too): with the plain step, warnings
never fail the job, so a cleared rule could come back unnoticed.

```yaml
      - name: Check the VBA house style (warnings fail)
        shell: bash
        run: |
          python .vba-house-style/skills/vba-house-style/scripts/check_vba_style.py --format github --ignore CompareMode,ComponentHeader,LocalName src | tee findings.txt
          if grep -q '^::warning' findings.txt; then
            echo "::error::VBA style warnings found"
            exit 1
          fi
```

From now on, a rule that is not in the list fails the job as soon as it
fires: a rule that is clean today stays clean.

### 4️⃣ Remove one rule per pull request

1. Pick a rule from the list, ideally a mechanical one (`NextCounter`,
   `CompareMode`, `NullString`, `Separator`) before the bigger ones
   (`HeaderMissing`, `Indent`).
2. Ask Claude: *"Fix every `NextCounter` finding in `src\` in the VBA house
   style, without changing behavior"*.
3. Run the checker with the rule no longer in `--ignore`, review the diff,
   and drop the rule from the workflow in the same pull request.
4. Where an exception is deliberate, use `style-ignore:` on that line and
   say why ([how](Checker#-suppressing-a-finding)).

> 💡 **Test in the VBE.** The skill keeps behavior, but a big reformat still
> deserves one import into a copy of the workbook and a compile
> (**Debug > Compile VBAProject**) before merging.

---

⬅️ [Checker](Checker) · ➡️ [FAQ](FAQ)
