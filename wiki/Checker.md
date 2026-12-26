# 🔍 Checker

[![Python](https://img.shields.io/badge/python-3.9%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](#-requirements)
[![Dependencies](https://img.shields.io/badge/dependencies-none-2EA44F?style=for-the-badge)](#-requirements)
[![Formats](https://img.shields.io/badge/output-text%20%C2%B7%20github-555555?style=for-the-badge)](#-output)
[![Exit codes](https://img.shields.io/badge/exit-0%20%C2%B7%201%20%C2%B7%202-1F6FEB?style=for-the-badge)](#-exit-codes)

`check_vba_style.py` reports what breaks the house style in exported VBA.
It runs on its own, with or without Claude, and the skill runs it too. The
rules are listed, with what each one reports, in the
[rule table of `SKILL.md`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/SKILL.md#rule-ids-and-suppression);
this page is about running it.

---

## 🧰 Requirements

- 🐍 Python 3.9 or later; CI runs the tests on 3.9 and 3.12.
- 📦 Standard library only: nothing to `pip install`.
- 📄 One file: copy
  [`check_vba_style.py`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/scripts/check_vba_style.py)
  anywhere, or run it from a clone of the repository.

## ▶️ Usage

```text
python check_vba_style.py [--fix] [--max-line N] [--format {text,github}]
                          [--ignore RULE[,RULE...]] PATH [PATH ...]
```

Each `PATH` is a `.bas`, `.cls` or `.frm` file, or a folder searched
recursively for them. From a clone, in Windows PowerShell:

```powershell
$check = 'skills\vba-house-style\scripts\check_vba_style.py'
python $check src\                                  # report
python $check --fix src\                            # normalize whitespace, then report
python $check --format github src\                  # GitHub Actions annotations
python $check --ignore HeaderMissing,LocalName src\ # skip two WARN rules
python $check --max-line 100 src\                   # tighter line limit (0 = off)
python $check src\M_Report.bas src\C_Invoice.cls    # single files
```

| Option | Effect |
|---|---|
| `--fix` | rewrites whitespace and banner widths, which cannot change behavior, then reports ([details](#---fix)) |
| `--max-line N` | warns on lines longer than `N` (default 120; `0` turns it off) |
| `--format text` | one plain line per finding (default) |
| `--format github` | one GitHub Actions annotation per finding ([CI integration](CI-integration)) |
| `--ignore RULE[,RULE...]` | drops WARN findings of these rules; repeatable ([details](#-suppressing-a-finding)) |

## 📤 Output

Text format, one line per finding, then a summary (a module saved with LF
endings, on Windows):

```text
ERROR src\M_Sales.bas: [CrLf] line endings are not all CRLF
ERROR src\M_Sales.bas: [FinalCrLf] file does not end with CRLF
WARN  src\M_Sales.bas:13: [CompareMode] instr without an explicit compare mode
WARN  src\M_Sales.bas:15: [NextCounter] Next without the counter name
2 error(s)
```

- **Level**: `ERROR` or `WARN`.
- **Where**: the file and, when the finding is about one line, its number.
  File-level findings (`CrLf`, `ComponentHeader`, ...) have no number.
- **Rule**: the rule ID in brackets, the name you pass to `--ignore` and
  `style-ignore:`.
- **Summary**: the number of ERROR findings only. Warnings are not counted.

GitHub format, the same findings as workflow commands (paths always with
`/`):

```text
::error file=src/M_Sales.bas,title=vba-house-style/CrLf::line endings are not all CRLF
::error file=src/M_Sales.bas,title=vba-house-style/FinalCrLf::file does not end with CRLF
::warning file=src/M_Sales.bas,line=13,title=vba-house-style/CompareMode::instr without an explicit compare mode
::warning file=src/M_Sales.bas,line=15,title=vba-house-style/NextCounter::Next without the counter name
2 error(s)
```

A step that prints these lines shows each finding on the line of the pull
request it names. The summary line and the exit code do not change.

## 🚦 Exit codes

| Code | Meaning |
|---|---|
| `0` | ✅ no ERROR finding; WARN findings may remain |
| `1` | ❌ at least one ERROR finding, or a named `.bas` / `.cls` / `.frm` file that cannot be read: it is reported as `ERROR <path>: cannot read the file (<reason>)`, counted in the summary, and the other files are still checked |
| `2` | ⛔ bad arguments: an unknown option, no `PATH`, a `PATH` that does not exist, an unknown rule in `--ignore`, or an ERROR rule in `--ignore`. Nothing is checked or fixed |

> ⚠️ **Warnings never fail the run.** To fail CI on warnings too, see
> [CI integration](CI-integration#-fail-on-warnings-too).
>
> ⚠️ **A path that does not exist stops the run** with exit code `2` and
> `path does not exist: <path>` on stderr, before anything is checked or fixed.
> Two cases still end with `0`: a folder with no `.bas`, `.cls` or `.frm` file
> prints `no .bas/.cls/.frm file found: <path>` on stderr, and an existing file
> of another type is skipped with `skip (not .bas/.cls/.frm): <path>`. Read
> stderr when a run looks too clean.

## 🧽 `--fix`

`--fix` rewrites only what cannot change behavior, then reports as usual:

| | Fixed | Left alone |
|---|---|---|
| ↩️ | line endings to CRLF, plus a final CRLF | the code and the string literals |
| ␣ | trailing spaces and tabs | blank lines, headers, names |
| ⇥ | **leading** tabs, 4 spaces each | a tab **inside** a line (still an ERROR) |
| 📏 | a banner line of one character (all `-` or all `=`) brought to 80 characters | a banner that mixes `-` and `=`; the centering of titles (`TitleCenter` reports it) |
| 🖼️ | | the text of the `.frm` designer block (`VERSION` ... first `Attribute` line); only its line endings become CRLF |

Bytes are read and written as latin-1, so the Windows code page of the
export is kept. It prints `fixed: <file>` for each file it changed.

> 💡 Commit first, then run `--fix`: `git diff` then shows exactly what it
> touched.

## 🙈 Suppressing a finding

Only WARN findings can be suppressed; ERROR findings never are.

**Everywhere**, for example to adopt the style one rule at a time:

```powershell
python $check --ignore HeaderMissing,LocalName src\
python $check --ignore HeaderMissing --ignore LocalName src\   # same thing
```

An unknown rule name, or an ERROR rule, stops the run with exit code `2`.

**On one line**, for a deliberate exception: end the trailing comment of a
code line with `style-ignore:` and the rule names.

```vb
        Dim strLegacy           As String       'Kept for the old API ' style-ignore: LocalName
```

- ✅ It works only at the end of a line that holds code: header and banner
  findings need `--ignore`.
- ✅ Put it on the line the finding reports; for a statement continued with
  ` _`, on its last line.
- ✅ For a finding that stands for a group (`Indent`, `BlankSection`, "N
  more"), put it on the first offender: the whole group is dropped.
- ✅ The directive does not count toward the line length, and a trailing
  comment that is only a directive does not count for declaration alignment.
- 📝 Name the reason next to it: a directive is a decision, not a way to
  silence the checker.

## 🧪 Try it on the worked example

From a clone:

```powershell
python skills\vba-house-style\scripts\check_vba_style.py skills\vba-house-style\references
```

```text
0 error(s)
```

[`M_Example.bas`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/references/M_Example.bas)
must stay clean: CI fails otherwise. For a messy module and its clean
version, see [Before and after](Before-and-after).

---

⬅️ [Before and after](Before-and-after) · ➡️ [CI integration](CI-integration)
