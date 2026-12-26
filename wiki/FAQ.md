# ❓ FAQ

[![Rules](https://img.shields.io/badge/rule%20table-SKILL.md-6f42c1?style=for-the-badge)](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/SKILL.md#rule-ids-and-suppression)
[![Issues](https://img.shields.io/github/issues/danielep71/VBA-HOUSE-STYLE?style=for-the-badge&logo=github)](https://github.com/danielep71/VBA-HOUSE-STYLE/issues)

Common findings and how to fix them. Every rule, with what it reports, is in
the [rule table of `SKILL.md`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/SKILL.md#rule-ids-and-suppression).

- [🧾 Files and whitespace](#-files-and-whitespace)
- [📏 Headers and banners](#-headers-and-banners)
- [🧱 Procedure body](#-procedure-body)
- [🔤 Names and statements](#-names-and-statements)
- [🔍 The checker itself](#-the-checker-itself)
- [🤖 The skill](#-the-skill)

---

## 🧾 Files and whitespace

### ❌ `CrLf` and `FinalCrLf` in CI, but not on my PC

Git converted the files to LF when it stored them, and the CI runner checks
them out that way. Add `*.bas text eol=crlf` (and the same for `.cls` and
`.frm`) to `.gitattributes`, then `git add --renormalize .` once
([details](CI-integration#-before-you-start-line-endings)).

### ❌ `Tab` is still there after `--fix`

`--fix` replaces **leading** tabs only. A tab inside a line, for example
before a trailing comment, is left to you: replace it with spaces.

### ❌ `TrailingSpace`

Run `--fix`. It strips trailing spaces and tabs everywhere except in the
text of the `.frm` designer block.

### ❌ `VbName`

`Attribute VB_Name = "..."` must equal the file name without its extension:
`M_Report.bas` holds `Attribute VB_Name = "M_Report"`. Rename the file to
match; renaming the component changes the name callers use.

### ❌ `OptionExplicit`

Add `Option Explicit` after the `Attribute` lines. Then compile
(**Debug > Compile VBAProject**): every variable it flags was undeclared
before, and needs a `Dim`.

## 📏 Headers and banners

### ❌ `BannerWidth`

A banner line is `'` followed by exactly 79 dashes: 80 characters in all. A
banner that a font or an editor made "look right" is often one dash short.
`--fix` brings every banner made of one character (all dashes, or all `=`)
to 80 characters; banners of 1.x, with 78 dashes, need only that.

### ⚠️ `HeaderMissing` on every procedure of a legacy module

Expected: legacy code has no nine-field headers. Ask Claude to write them
(*"Add house-style headers to `src\M_Report.bas`"*); the skill writes what
the code shows and flags what it cannot tell. Until then,
`--ignore HeaderMissing` ([adopting on legacy code](CI-integration#-adopting-the-style-on-legacy-code)).

### ⚠️ `HeaderMissing` on a small helper

A `Private` procedure of at most 15 code lines may use a compact header:
`PURPOSE` and the Author and Updated lines, plus any other field that says
something useful, in the usual order.

A `Public` or `Friend` procedure of at most 5 code lines may use a reduced
header: `PURPOSE`, `INPUTS`, `RETURNS`, `ERROR POLICY` and the Author and
Updated lines, plus any other field that says something useful. Event
procedures and longer `Public` and `Friend` procedures use all nine.

### ⚠️ `UpdatedDate`

`UPDATED` (module, class) and the Updated line (procedure) must be a real
`YYYY-MM-DD` date: `2026-02-30` is reported, and so is `15/01/2026`.

### ⚠️ `AuthorUpdated`

Since 2.0.0 a procedure header ends with two lines, right before its closing
banner:

```vb
' Author: Jane Doe
' Updated: 2026-12-16
```

The rule reports the old `' UPDATED` label or an `' AUTHOR` label in a
procedure header, an empty `Author`, a line not written exactly as
`' Author: <name>` or `' Updated: YYYY-MM-DD`, and an Updated line that is
not right after the Author line. To migrate, replace the two lines

```vb
' UPDATED
'   2026-01-15
```

with the two lines above, keeping the date. The name is yours to choose: the
checker only asks that it is not empty. Module and class headers keep
`UPDATED`.

### ⚠️ `InputsSignature`

The names under `INPUTS` (lines at exactly 3 spaces holding one identifier)
must match the parameters of the signature (letter case aside). A procedure
without parameters says `None`.

### ⚠️ `TitleCenter`

The procedure title sits centered in the 79 columns after the apostrophe.
Easiest fix: copy a title line from
[`M_Example.bas`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/references/M_Example.bas)
and let Claude re-center it, or count: left padding is
`(79 - length) / 2`, rounded down.

## 🧱 Procedure body

### ⚠️ `DeclareMissing`

A procedure with local variables or an error handler needs a `DECLARE`
section, starting with `Const PROC_NAME As String = "<Component>.<Procedure>"`.

### ⚠️ `ExitProcedure`

Before the error label, the `EXIT PROCEDURE` section must leave with
`Exit Sub`, `Exit Function` or `Exit Property`; otherwise the code falls
through into the handler.

### ⚠️ `ErrorCapture`

The first statements after the error label must read `Err`
(`ErrorNumber = Err.Number`, `ErrorDescription = Err.Description`). A
cleanup call or `On Error` before them clears `Err`, and the real error is
lost.

### ⚠️ `RaiseSource`

In a procedure that declares `PROC_NAME`, every `Err.Raise` passes
`PROC_NAME` as its source (second argument or `Source:=`). Adding it changes
`Err.Source` for the caller: say so in the pull request.

### ⚠️ `SetNothing`, but I do release it

The release must be in the `EXIT PROCEDURE` section (or, in a procedure
without that section, after the last `Set`). A release only in the error
handler does not count. `Static` variables, parameters and `For Each`
counters are not checked.

### ⚠️ `Indent` is reported once, but many lines are wrong

`Indent` reports one finding per section and kind (statement or intent
comment), on the first offender. Fix that one and run again, or let Claude
re-indent the section.

### 🤔 `Indent` says nothing about a procedure I know is wrong

The rule skips a procedure it cannot read with certainty: one with `:`
between statements, line numbers, unbalanced blocks, or a block opened or
closed inside `#If`. Fix `Separator` first, then run again.

### ⚠️ `ContinuationIndent` on arguments aligned under a parenthesis

Continuation lines go 4 spaces right of the statement's first line;
alignment under an opening parenthesis is reported. Re-indent, or
`--ignore ContinuationIndent` while you adopt the style.

## 🔤 Names and statements

### ⚠️ `LocalName` on `i`, `j`, `n`

Local variables are PascalCase and descriptive: `RowIndex`, `MatchCount`.
Hungarian prefixes (`strName`, `lngCount`, `rngData`) are reported too;
`Strength` and `Intent` are words, not prefixes. Module-level variables,
constants and parameters are not checked.

### ⚠️ `CompareMode`

`InStr` and `StrComp` name the compare mode. Without `Option Compare Text`
in the module, the default was binary, so `vbBinaryCompare` keeps behavior:
`InStr(1, Text, Part, vbBinaryCompare)`.

### ⚠️ `NullString`

Write `vbNullString` instead of `""`, and test emptiness with `Len(x) = 0`
or `LenB(x) = 0`.

### 🤔 `Len` or `VBA.Len`?

Write `Len`. The skill leaves out the `VBA.` qualifier and removes it when
it restyles a file, except where a project name collides with a library
function (`Format`, `Replace`): there `VBA.` is needed and stays. The
checker accepts both forms, so existing code does not fail.

### ⚠️ `ParamByVal` and `ParamType`

Every parameter says `ByVal` or `ByRef` and `As <type>`. VBA passes a parameter
`ByRef` when you say nothing, so `ByRef` keeps behavior exactly. `ByVal` is
the same only if the routine never assigns the parameter: when it does, the
caller's variable used to change, and with `ByVal` it no longer does. An array
parameter must stay `ByRef`.

### ⚠️ `Separator`

One statement per line. Split `x = 1: y = 2` into two lines. In a one-line
`If a Then b: c`, both statements run only when `a` is true: write a block
`If` with both inside it. A label (`ErrorHandler:`) is not a separator.

### ⚠️ `CaseElse`

Every `Select Case` needs a `Case Else`. If a value outside the cases was
silently ignored before, an empty `Case Else` with an intent comment keeps
behavior. Raising an error there changes what the caller sees: decide it with
the owner of the code. For a deliberate exception, end the `Select Case` line
with `' style-ignore: CaseElse` and say why.

### ⚠️ `Align` in a block of declarations

Within a block of declarations (module top and `DECLARE`), `As` sits in one
column and the trailing `'comment` in another, both on multiples of 4. Copy
the shape of a block from
[`M_Example.bas`](https://github.com/danielep71/VBA-HOUSE-STYLE/blob/main/skills/vba-house-style/references/M_Example.bas),
or let Claude align it; `--fix` does not move columns.

### ⚠️ `LineLength` on a long string

String contents and the trailing comment of an aligned declaration do not
count; the code around them does. Break the line after an operator with
` _`, continuation 4 spaces right.

## 🔍 The checker itself

### 🤔 The run is clean, but I expected findings

Read stderr. A path that does not exist stops the run with exit code `2`, so
that case cannot look clean. Two cases can: a folder with no `.bas`, `.cls` or
`.frm` file prints `no .bas/.cls/.frm file found: <path>`, and a file of
another type is skipped with `skip (not .bas/.cls/.frm)`. Both end with `0`.

### ⛔ `--ignore Tab` stops with exit code 2

ERROR rules cannot be ignored, and neither can an unknown name: rule names
are case-sensitive (`NextCounter`, not `nextcounter`).

### 🤔 `style-ignore:` does nothing

It works only at the end of a trailing comment on a line that holds code,
names the rule exactly, and goes on the line the finding reports (the last
line of a continued statement). Header and banner findings need `--ignore`
([details](Checker#-suppressing-a-finding)).

### 🤔 Does `--fix` change my code?

No. It changes line endings, trailing whitespace, leading tabs and the width
of banner lines only, and never the text of the `.frm` designer block
([details](Checker#---fix)).

## 🤖 The skill

### 🤔 Will the skill rename my public procedures?

No. Formatting keeps behavior: no renamed public members, no changed
signatures, no edited string literals. When a rule would need a visible
change (for example an error handler that changes what the caller sees), the
skill proposes it instead of doing it. See [Before and after](Before-and-after)
for what changes and what does not.

### 🤔 The skill shows up twice

It is installed two ways. Keep one ([Installation](Installation)).

### 🤔 Does it touch `.frx` files or the designer block?

Never. They are written by the VBE.

---

⬅️ [CI integration](CI-integration) · ➡️ [Release process](Release-process)
