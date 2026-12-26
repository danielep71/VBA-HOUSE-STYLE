# Checker regression fixtures

Invented VBA modules, and the checker output on them. A change to
`check_vba_style.py` that alters any finding makes `tests/test_fixtures.py`
fail with a diff, so a rule change is always a visible, reviewed change.

Everything here is invented. Names, procedures and the author (`Jane Doe`) do
not come from any real project, and the plugin ZIP does not contain this
folder.

## What is here

| Path | Content |
| --- | --- |
| `modules/` | 14 modules: 4 clean (`M_Invoice.bas`, `M_Strings.bas`, `C_Stack.cls`, `UF_Login.frm`) and 10 that are wrong on purpose |
| `expected/report.txt` | The report of the checker on `modules/` |
| `expected/fixed/` | The bytes of each module that `--fix` changes, after the fix |
| `expected/report_after_fix.txt` | The report on a copy of `modules/` after `--fix`: only what `--fix` cannot repair |
| `regenerate.py` | Rebuilds `expected/` |

The modules that are wrong on purpose:

| Module | What is wrong | Rules |
| --- | --- | --- |
| `M_BadLineEndings.bas` | LF endings, no final line break | `CrLf`, `FinalCrLf` |
| `M_BadWhitespace.bas` | a tab, trailing spaces | `Tab`, `TrailingSpace`, `Align` |
| `M_BadBanners.bas` | banners of 78 and 81 characters | `BannerWidth` |
| `M_BadName.bas` | `VB_Name` differs from the file name | `VbName`, `ProcName` |
| `M_BadHeaders.bas` | no `Option Explicit`, no component header, a reduced procedure header with fields missing | `OptionExplicit`, `ComponentHeader`, `HeaderMissing` |
| `M_BadStatements.bas` | `InStr` without a compare mode, `""`, `:` separator, no `Case Else`, no scope, no `ByVal`, no return type | `CompareMode`, `NullString`, `Separator`, `CaseElse`, `Scope`, `ParamByVal`, `ReturnType` |
| `M_BadDeclarations.bas` | misaligned declarations, a Hungarian prefix, a lower-case constant | `Align`, `LocalName`, `ConstCase` |
| `M_BadErrorHandling.bas` | `On Error GoTo` outside `INITIALIZE`, no capture first, string source in `Err.Raise`, no `Exit`, object not released | `OnErrorInit`, `ErrorCapture`, `RaiseSource`, `ExitProcedure`, `SetNothing` |
| `M_Directives.bas` | a long line, and two findings dropped by `style-ignore:` | `LineLength` (one finding; `LineLength` and `Align` are dropped on the marked lines) |
| `C_BadClass.cls` | wrong component `INPUTS` text, an extra blank line after a signature | `InputsComponent`, `BlankSignature` |

## Change the checker on purpose

1. Change the checker.
2. Run `python tests/fixtures/regenerate.py`.
3. Read `git diff tests/fixtures/expected`. Every changed line must be a change
   you meant to make; a line you did not expect is a false positive or a
   missed finding.
4. Commit the checker change and the new expected files together.

To add a case, add a module to `modules/` (keep it invented, with `Jane Doe` as
author), run the script, and add a row to the table above.

## Line endings

`.gitattributes` marks `tests/fixtures/**` as `-text`: Git stores and checks
out the bytes exactly as committed, on Linux and on Windows. The modules are
CRLF, except `M_BadLineEndings.bas`, which is LF on purpose. Do not open and
save them with an editor that rewrites line endings, and do not run the
checker with `--fix` on `modules/` itself: the test fix runs on a copy.
