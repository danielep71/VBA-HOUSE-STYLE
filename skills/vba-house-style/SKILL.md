---
name: vba-house-style
description: Format, write or review exported VBA source (.bas, .cls, .frm) in the house style - 80-column comment banners, a fixed nine-field documentation header on every module and procedure (procedures end with inline Author and Updated lines), DECLARE/INITIALIZE/.../EXIT PROCEDURE/ERROR HANDLER section banners, two-level statement indentation under one-line intent comments, column-aligned declarations, CRLF line endings. Use when the user asks to format, restyle, tidy, document or review VBA code, or writes new VBA in a repository that should follow this style.
---

# VBA house style

Apply this style to exported VBA components: standard modules (`.bas`),
class modules (`.cls`) and the code part of UserForms (`.frm`). The binary
`.frx` file and the designer block at the top of a `.frm` (from `VERSION` to
the first `Attribute` line) are written by the VBE: never edit them.

`references/M_Example.bas` is a complete worked example of every rule below.
Read it before formatting anything; copy its shapes rather than inventing new
ones.

## Workflow

1. Read the whole file first. Note the component kind (MODULE / CLASS /
   FORM), the project prefix already in use (for example `DP_`, `INV_`) and
   any existing comments worth keeping.
2. Run the checker in report mode to see the mechanical problems:
   `python scripts/check_vba_style.py <files or folders>`. Besides layout it
   warns on statement-level slips: `Next` without its counter, `:` between
   statements, `InStr` / `StrComp` without a compare mode, parameters
   without `ByVal` / `ByRef` or `As`, a function without `As`, and `= ""`
   where `vbNullString` is expected, `Select Case` without `Case Else`, and
   local variables with a Hungarian prefix or a name that is not
   PascalCase, a procedure without `Public` / `Private` / `Friend`, a
   module-level constant that is not `UPPER_SNAKE_CASE`, and `As` or a
   trailing `'comment` out of column within a group of declarations (module
   top and `DECLARE` sections), a procedure title that is not UPPERCASE or not
   centered, a section label that is not UPPERCASE, not one space after
   the apostrophe, or missing its opening or closing banner line, and a
   statement or intent comment out of indentation in a body section, blank
   lines out of place around section banners, group banner blocks, the
   header and `End` (section 6). In the
   headers it warns on field text not at 3 spaces, an `UPDATED` that is not a
   real `YYYY-MM-DD` date, a `Sub` whose `RETURNS` is not `Nothing`, and
   `INPUTS` that do not match the signature (or are not `None at module
   level` / `None at class level` in the component header). It also
   checks the body sections of
   section 6: `DECLARE` starting with the right `PROC_NAME`, `On Error GoTo`
   in `INITIALIZE`, the error label at column 0, the section order, and the
   clean exit in `EXIT PROCEDURE` before the label. One-line procedures and
   compact `Private` procedures are exempt. In a GitHub Actions workflow add
   `--format github`: each finding becomes an `::error` / `::warning`
   annotation on the line it names; the exit code does not change.
3. Reformat by hand following the rules below. Formatting is **behavior
   preserving**: never rename public members, change signatures, reorder
   `Attribute` lines, alter string literals, or change logic. If a rule would
   require a behavioral change (for example adding an error handler that
   changes what the caller sees), propose it instead of doing it.
4. Run `python scripts/check_vba_style.py --fix <files>` to normalize
   whitespace, line endings and banner width, then run it again in report
   mode until it is
   clean (or every remaining warning is a deliberate exception you can name;
   see "Rule IDs and suppression").
5. Summarize what changed. Write header text in the repository's language
   (English by default) and never mention an AI assistant in comments.

## 1. File-level rules

- Line endings CRLF, file ends with CRLF, no tabs, no trailing whitespace.
  Exception: the `.frm` designer block keeps the VBE's bytes exactly.
- Encoding: leave as exported (Windows code page). Do not convert to UTF-8.
- Indent unit: 4 spaces.
- Order at the top of the code: the `Attribute` lines, one blank line,
  `Option Explicit` (plus `Option Private Module` / `Option Compare` when the
  file already uses them), one blank line, then the component header.
- Keep `.editorconfig` / `.gitattributes` consistent with this when the repo
  has them (`*.bas/*.cls/*.frm`: `eol=crlf`, 4 spaces).

## 2. Banners

Every banner line is exactly 80 characters: an apostrophe and 79 dashes.

```
'-------------------------------------------------------------------------------
```

A test-harness module may use `=` instead of `-` for its component header
only; keep whichever one the file already uses.

Three banner kinds:

- **Section banner** (declarations sections and procedure-body sections):
  title left-aligned after one space, UPPERCASE.

  ```
  '-------------------------------------------------------------------------------
  ' PRIVATE CONSTANTS
  '-------------------------------------------------------------------------------
  ```

  One blank line goes above a section banner and none below it: the first
  declaration, statement, comment or label follows the closing banner line
  directly.

- **Procedure title banner**: title UPPERCASE, centered in the 79 columns
  after the apostrophe (leading spaces = `(79 - len(title)) // 2`). The title
  is a short verb phrase describing the procedure, not its identifier.

- **Group banner** (separates families of procedures in a long module): an
  empty comment line above and below a centered title, all wrapped in two
  banner lines and surrounded by one empty `'` line.

  ```
  '
  '-------------------------------------------------------------------------------
  '
  '                                   SETTINGS
  '
  '-------------------------------------------------------------------------------
  '
  ```

## 3. Component header

Immediately after `Option Explicit` and one blank line: a lone `'` line, then
the banner with `' MODULE: <Name>` or `' CLASS: <Name>` (UserForms and
document modules such as `ThisWorkbook` use `MODULE:`), then the nine fields
below, then a closing banner.

## 4. The nine documentation fields

Module, class and procedure headers all use the same fields, in this order,
each a single-space-indented UPPERCASE label followed by text indented three
spaces, with a lone `'` line between fields. A procedure header replaces
`UPDATED` with the Author and Updated lines:

1. `PURPOSE` - one or two sentences on what it does.
2. `WHY THIS EXISTS` - the problem it solves or why it is shaped this way.
3. `INPUTS` - `None`, or each parameter name on its own line (3 spaces) with
   its description on the next lines (5 spaces), parameters separated by `'`.
   Module/class level: `None at module level` / `None at class level`.
4. `RETURNS` - `Nothing` for a Sub, otherwise the value and its edge cases.
5. `BEHAVIOR` - what happens, in order; bullet lists use `'     - item`.
6. `ERROR POLICY` - what raises, what is suppressed, what is best-effort.
   `None` is allowed for trivial getters.
7. `DEPENDENCIES` - object models, other components, members it calls.
8. `NOTES` - design decisions, caveats, call examples (code examples indented
   7 spaces). `None` when there is nothing to say.
9. `UPDATED` - the date of the last substantive change, `YYYY-MM-DD`.
   Module and class headers only: a procedure header ends with the Author
   and Updated lines instead (below).

**Author and Updated lines.** Every procedure header, whatever its scope and
length, ends with two inline lines, after a lone `'` line and right before
the closing banner:

```
' Author: Jane Doe
' Updated: 2026-12-16
```

`Author` is the name of the person responsible for the procedure, written
after `' Author: ` (one space after the colon); keep the name already there
when you edit a procedure. For a new procedure use the name the user gives,
otherwise the repository's Git author (`git config user.name`); if neither is
known, ask. `Updated` is the date of the last substantive change,
`YYYY-MM-DD`, on the line right after `Author`. Extra sections go before the
`Author` line. Module and class headers keep the `UPDATED` field.

The checker reads `INPUTS` names as the lines at exactly 3 spaces that hold
one identifier; when another line sits at 3 spaces it does not compare the
names with the signature.

No field is ever omitted; write `None` instead.

**Compact header.** A `Private` procedure whose body has at most 15 code
lines (comments and blank lines not counted) may use a compact header:
`PURPOSE` and the Author and Updated lines, plus any of the other fields that
say something useful, still in the order above. `M_Greeting_GetPrefix` in
`references/M_Example.bas` is a compact header: `PURPOSE`, `RETURNS`, Author,
Updated.

**Reduced header.** A `Public` or `Friend` procedure (a procedure with no
scope keyword is `Public`) whose body has at most 5 code lines (comments and
blank lines not counted) may use a reduced header: `PURPOSE`, `INPUTS`,
`RETURNS`, `ERROR POLICY` and the Author and Updated lines, the fields callers
rely on. The
other fields may be added when they say something useful, still in the order
above. Event procedures (in a class or form, a `Sub` with an underscore in its
name, such as `Workbook_Open` or `cmd_Save_Click`, since members are
PascalCase) and `Public` or `Friend` procedures of 6 lines or more use all
nine. `M_Greeting_HasPrefix` in `references/M_Example.bas` is a reduced
header.

**Extra sections.** A module, class or procedure header may add its own
UPPERCASE sections (for example `PUBLIC SURFACE`) after the standard fields
and before `UPDATED` (module, class) or the Author line (procedure), which
always come last.

Do not invent facts: if you
cannot tell from the code why something exists, write what the code shows and
flag the gap to the user rather than guessing. When you reformat without
changing behavior, keep the existing `UPDATED` date; when you change behavior,
set it to today.

## 5. Declarations section (top of module)

Use section banners, in this order, omitting empty ones:
`PRIVATE TYPES`, `WINDOWS API DECLARATIONS`, `PRIVATE CONSTANTS`,
`PUBLIC CONSTANTS`, `PUBLIC ENUMS`, `PUBLIC TYPES`, `PUBLIC STATE`,
`PRIVATE STATE` (classes: `PRIVATE CONSTANTS`, `PRIVATE VARIABLES`, ...).
A file may add its own clearly named sections (for example
`TEST FAULT INJECTION STATE`).

- Everything under a section banner is indented 4 spaces.
- Align `As` in one column and the trailing `'comment` in another, within each
  block; columns fall on multiples of 4. Every declaration gets a trailing
  comment (no space after the apostrophe: `'Live clock interval`).
- Blank lines separate logical groups inside a section.
- Naming: constants `UPPER_SNAKE_CASE` with the project prefix
  (`<PFX>_ERR_NO_OWNER`); Win32 constants keep their SDK names (`GWL_STYLE`);
  module-private variables `m` + PascalCase (`mIsInitialized`, or
  `m<PFX>_Name` in shared modules); public globals `g<PFX>_Name`;
  enums and types `<PFX>_PascalCase` (Win32 structs keep SDK names).
- API declarations: `#If Mac Then` / `#Else` / `#If VBA7 Then` ... `PtrSafe`
  ... `#Else` ... legacy `#End If`, nested 4 spaces per level; one parameter
  per line after `( _`, each `ByVal`/`ByRef` explicit.
- Error-number constants: one block per procedure family, documented with a
  comment line above the block.

## 6. Procedure layout

```
<Signature>
                                  <- one blank line
'                                 <- lone apostrophe
'-------------------------------------------------------------------------------
'                           CENTERED TITLE
'-------------------------------------------------------------------------------
' PURPOSE ... (fields, or compact / reduced) ... ' NOTES
'                                 <- lone apostrophe
' Author: <name>
' Updated: YYYY-MM-DD
'-------------------------------------------------------------------------------
                                  <- one blank line
<body sections>
                                  <- one blank line
End Sub
```

- Signature: explicit visibility (`Public` / `Private` / `Friend`), explicit
  `ByVal` / `ByRef` on every parameter, explicit `As` type on parameters and
  functions. A signature that does not fit on one line puts each parameter on
  its own line, indented 4, ending in `, _`; the closing `)` follows the last
  parameter. When the signature is multi-line, the lone `'` follows it
  directly with no blank line.
- Exactly one blank line between `End Sub/Function/Property` and the next
  signature or group banner block; two blank lines between the declarations
  section and the first group banner block; one blank line between a group
  banner block and the signature below it.
- Naming: in standard modules, public and private procedures are
  `<ModulePrefix>_<Area>_<Verb><Object>` (for example
  `M_Settings_GetNamespace`); event handlers keep VBA's required names
  (`UserForm_Initialize`, `mLabel_Click`); class members are PascalCase.
  Do not rename existing public procedures while formatting.

### Body sections

The body is a sequence of section banners. Standard ones, in this order:

| Section | Contains |
|---|---|
| `DECLARE` | `Const PROC_NAME As String = "<Component>.<Procedure>"`, then a blank line, then every `Dim` (aligned `As`, aligned `'comment`) |
| `INITIALIZE` | `On Error GoTo ErrorHandler` and initial state |
| task-specific sections | `VALIDATE INPUTS`, `NORMALIZE INPUTS`, `LOAD SETTINGS`, `STORE REFERENCES`, `RETURN VALUE`... - a short UPPERCASE verb phrase per logical step |
| `EXIT PROCEDURE` | the clean exit (`Exit Sub` / `Exit Function`, preceded by cleanup) |
| `ERROR HANDLER` | the label at column 0, then capture / cleanup / re-raise |

Trivial procedures (a one-line getter) keep only the task sections they need;
`DECLARE` / `INITIALIZE` / `EXIT PROCEDURE` / `ERROR HANDLER` appear only
when there is something to put in them.

### Statements: intent comment + double indent

Inside a section, every statement or small group of statements is preceded by
a one-line intent comment at 4 spaces (no space after `'`), and the code sits
at 8 spaces. Nested blocks add 4 spaces per level from there.

```
'-------------------------------------------------------------------------------
' VALIDATE REFERENCES
'-------------------------------------------------------------------------------
    'Reject a missing owner form
        If OwnerForm Is Nothing Then
            Err.Raise vbObjectError + <PFX>_ERR_NO_OWNER, PROC_NAME, _
                "OwnerForm cannot be Nothing"
        End If
    'Store the owner form reference
        Set mOwnerForm = OwnerForm
```

- The intent comment says *why/what*, in sentence case, no final period
  (a multi-line intent comment continues at 4 spaces).
- One intent comment can cover several closely related statements.
- Labels (`ErrorHandler:`, `CleanExit:`, `SafeExit:`) are at column 0.
- `Else`, `ElseIf` and `End If` sit at the column of their `If`; `Next`,
  `Loop`, `Wend`, `End With` and `End Select` at the column of their opening
  statement. In a `Select Case`, each `Case` is indented 4 from
  `Select Case` and its statements 4 more:

```
    'Pick the label for the style
        Select Case Style
            Case EX_GreetingFormal
                Label = "Formal"
            Case Else
                Label = "Plain"
        End Select
```

- The checker reports, in every body section except `DECLARE`, a statement
  that is not at 8 spaces plus 4 per open block and an intent comment (text
  right after the apostrophe) outside any block that is not at 4 spaces. One
  finding per section and kind. Continuation lines (`ContinuationIndent`
  checks them), labels, `#If` lines, comments inside a block and
  commented-out code (`'` followed by spaces) are not checked; a procedure with a line it cannot classify (`:` between
  statements, a line number), with unbalanced blocks, or with a block opened
  or closed inside `#If` ... `#End If` is not reported.

### Error handling pattern

```
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    '...cleanup...
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, "<What failed>: " & ErrorDescription
```

Capture `Err` before any other call; raise custom errors as
`vbObjectError + <constant>` with `PROC_NAME` as the source.

The checker reads the `ERROR HANDLER` section from the label of the first
`On Error GoTo`. `ErrorCapture` reports a handler whose first statement does
not read `Err` (`Err.Number`, `Err.Description`, `Err.Source`, or `Err`
alone), and a statement that does not read `Err` before the last one that
does: a cleanup call or `On Error` there clears `Err` before it is read. A
nested block counts as one statement, by its opening line, so
`Select Case Err.Number` is a capture, while an `If` block that reads `Err`
only inside is not one. A handler with one `#If` ... `#End If` region is
read once for each of its branches, as the compiler sees it; a handler with
two or more regions is not checked. `RaiseSource` reports, in a procedure
that declares `PROC_NAME`, an `Err.Raise` whose source (the second
argument, or `Source:=`) is missing or is not `PROC_NAME`, also when the
call is continued over several lines.

## 7. Statement-level conventions

- The `VBA.` qualifier on library calls (`VBA.Len`, `VBA.Trim$`,
  `VBA.InStr`...) is optional, and the checker reports neither form. Write it
  when the code may lose a reference (a plain `Len` can then stop compiling
  with "Can't find project or library", while `VBA.Len` still compiles) or
  when the project defines a name that collides with a library function
  (`Format`, `Replace`). Otherwise keep the style of the file you edit. Prefer
  the `$` string variants. Use `LenB(x) = 0` or `Len(x) = 0` for empty checks,
  and `vbNullString` rather than `""`.
- Explicit compare mode in `InStr` / `StrComp` (`vbBinaryCompare` or
  `vbTextCompare`).
- `Next` always names its counter (`Next CharIndex`, `Next Ctl`).
- One statement per line; no `:` statement separators. Single-line
  `If ... Then <one statement>` is allowed for guards and `Exit`.
- Line continuation: break after an operator or comma, continuation lines
  indented 4 more than the statement; for `Err.Raise` keep number and source
  on the first line and the message on the next.
  `ContinuationIndent` reports, inside a procedure, a statement continued
  with ` _` whose continuation lines are not all at the column of its first
  line plus 4 (one finding per statement, on its first wrong line; a
  `style-ignore:` directive goes on the last line). Arguments aligned under
  an opening parenthesis are reported; continued comments (with every line
  they continue), module-level declarations and statements inside `#If` ...
  `#End If` are not checked.
- Local variables: PascalCase, descriptive (`NormalizedHoverMode`,
  `ShapeIndex`), no Hungarian prefixes; object variables released with
  `Set x = Nothing` in the exit/cleanup path. The checker reports a `Dim` or
  `Static` inside a procedure whose name is not PascalCase (`shapeIndex`,
  `Shape_Index`, a bare `i`) or starts with a lower-case `str`, `lng`,
  `int`, `obj`, `bln`, `dbl`, `var`, `rng`, `ws` or `wb` followed by a
  capital (`strName`); `Strength` and `Intent` are words. Module-level
  variables, constants and parameters are not checked. Whether a name is
  descriptive is left to the reviewer.
  `SetNothing` reports, on its `Dim` line, a local variable assigned with
  `Set <name> = <object>` that has no `Set <name> = Nothing` in the
  `EXIT PROCEDURE` section or, in a procedure without that section, after
  its last `Set`. A release only in the error handler does not count when
  `EXIT PROCEDURE` exists. The rule reads where the release is written, not
  which paths reach it. `Static` and module-level variables, every local of
  a `Static Sub` or `Static Function`, parameters, `Set <FunctionName> =`,
  `For Each` counters and variables never assigned with `Set` are not
  checked.
- `Select Case` with `Case Else` whenever unexpected values matter. The
  checker reports every `Select Case` without one (nested blocks are matched
  to their own `End Select`); add `Case Else` or name the exception.
- Keep lines readable (aim for 100 characters, hard limit 120). String
  literal contents and the trailing comment of an aligned declaration do not
  count toward the limit; the code around them does.

## Rule IDs and suppression

Every finding names its rule: `WARN  src\M_X.bas:12: [NextCounter] Next
without the counter name` (with `--format github`, the annotation title is
`vba-house-style/<rule>`). A WARN finding can be dropped in two ways; ERROR
findings never are.

- `--ignore RULE[,RULE...]` (repeatable) drops the named rules everywhere,
  for example to adopt the style one rule at a time. An unknown rule or an
  ERROR rule stops the checker with exit code 2.
- A trailing comment that ends in `style-ignore: RULE[, RULE]` drops the
  named rules on that code line only, for a deliberate exception:
  `Dim strLegacy As String ' style-ignore: LocalName`. The directive works
  only at the end of a line that holds code (not on comment lines, so header
  and banner findings need `--ignore`), and it must name the rule exactly.
  Put it on the line the finding reports (for a statement continued with
  ` _`, on its last line); for a finding that stands for a
  group (`Indent`, `BlankSection`, "N more"), that is the first offender,
  and the whole group is dropped. The directive does not count toward the
  line length, and a trailing comment that is only a directive does not
  count for declaration alignment.

Name the exception when you suppress a finding: a directive is a decision,
not a way to silence the checker.

| Rule | Level | Reports |
|---|---|---|
| `CrLf` | ERROR | line endings are not all CRLF |
| `FinalCrLf` | ERROR | file does not end with CRLF |
| `VbName` | ERROR | VB_Name does not match the file name |
| `OptionExplicit` | ERROR | missing Option Explicit |
| `Tab` | ERROR | tab character |
| `TrailingSpace` | ERROR | trailing whitespace |
| `BannerWidth` | ERROR | banner line not 80 characters |
| `LineLength` | WARN | line longer than --max-line |
| `ComponentHeader` | WARN | no ' MODULE: / ' CLASS: component header |
| `HeaderMissing` | WARN | header fields missing |
| `HeaderOrder` | WARN | header fields out of order |
| `HeaderExtra` | WARN | extra header section not before UPDATED or the Author line |
| `FieldIndent` | WARN | header field text not at 3 spaces |
| `UpdatedDate` | WARN | UPDATED or Updated line not a real YYYY-MM-DD date |
| `AuthorUpdated` | WARN | Author / Updated lines malformed, empty, apart, or the old UPDATED label |
| `ReturnsSub` | WARN | RETURNS of a Sub not Nothing |
| `InputsComponent` | WARN | component INPUTS not None at module / class level |
| `InputsSignature` | WARN | procedure INPUTS not matching the signature |
| `TitleCase` | WARN | procedure title not UPPERCASE |
| `TitleCenter` | WARN | procedure title not centered |
| `LabelIndent` | WARN | section label not one space after the apostrophe |
| `LabelCase` | WARN | section label not UPPERCASE |
| `LabelBanner` | WARN | section label without its opening or closing banner line |
| `BlankProcedures` | WARN | blank lines after the previous End not 1 |
| `BlankSection` | WARN | blank lines around a section banner |
| `BlankSignature` | WARN | blank lines after the signature |
| `BlankEnd` | WARN | blank lines before End not 1 |
| `BlankGroup` | WARN | blank lines around a group banner block |
| `SectionOrder` | WARN | body sections out of order |
| `ProcName` | WARN | DECLARE not starting with the right Const PROC_NAME |
| `DeclareMissing` | WARN | no DECLARE section for local variables or error handler |
| `OnErrorInit` | WARN | first On Error GoTo outside INITIALIZE |
| `ErrorLabel` | WARN | error label not found or not at column 0 |
| `ExitProcedure` | WARN | no Exit in EXIT PROCEDURE before the error label |
| `ErrorCapture` | WARN | error handler not capturing Err before other statements |
| `RaiseSource` | WARN | Err.Raise without PROC_NAME as the source |
| `SetNothing` | WARN | local object variable not set to Nothing |
| `Indent` | WARN | statement or intent comment out of indentation |
| `ContinuationIndent` | WARN | continuation line not indented 4 more than its statement |
| `Align` | WARN | As or trailing comment not aligned in a declaration group |
| `ConstCase` | WARN | module-level constant not UPPER_SNAKE_CASE |
| `LocalName` | WARN | local variable with a Hungarian prefix or not PascalCase |
| `CaseElse` | WARN | Select Case without Case Else |
| `NextCounter` | WARN | Next without the counter name |
| `Separator` | WARN | statement separator ':' |
| `CompareMode` | WARN | InStr / StrComp without a compare mode |
| `NullString` | WARN | "" instead of vbNullString |
| `ParamByVal` | WARN | parameter without ByVal or ByRef |
| `ParamType` | WARN | parameter without As type |
| `ReturnType` | WARN | Function or Property Get without As type |
| `Scope` | WARN | procedure without Public, Private or Friend |

## What not to do

- Do not touch `Attribute` lines, the `.frm` designer block, or `.frx` files.
- Do not change behavior, public names, signatures or string contents while
  formatting.
- Do not convert the file encoding or line endings to LF.
- Do not add a file to the target repository that mentions an AI assistant,
  and do not copy this skill into a public repository.
