# 🔄 Before and after

[![Before](https://img.shields.io/badge/before-20%20warnings-E5534B?style=for-the-badge)](#-before-a-routine-as-it-often-arrives)
[![After](https://img.shields.io/badge/after-0%20findings-2EA44F?style=for-the-badge)](#-after-the-same-routine-in-the-house-style)
[![Behavior](https://img.shields.io/badge/behavior-preserved-1F6FEB?style=for-the-badge)](#-what-changed-and-why-behavior-is-kept)

One small Excel routine, first as it often arrives (no comments, no
indentation, mixed letter case, a `:` separator, a continuation line at
column 0), then the same routine after the skill has formatted it. Both
versions were run through the checker of this release.

---

## 😬 Before: a routine as it often arrives

```vb
Attribute VB_Name = "M_Sales"
Option Explicit
Private Const errBlank as long = 1
function CountMatches(Sheet As Worksheet, ColumnIndex As Long, SearchText As String) As Long
dim i as long, n as long
dim strVal as string
Dim rng As Range
On Error GoTo eh
If SearchText = "" Then Err.Raise vbObjectError + errBlank, , "SearchText cannot be blank"
set rng = Sheet.UsedRange
For i = 1 To rng.Rows.Count
strVal = trim(rng.Cells(i, ColumnIndex).Value)
If instr(strVal, SearchText) > 0 Then n = n + 1: Debug.Print "match at row " & i & _
" in column " & ColumnIndex
next
countmatches = n
Exit Function
eh:
Err.Raise Err.Number, , "CountMatches failed: " & Err.Description
End Function
```

The checker finds no ERROR (the file has CRLF endings, `Option Explicit` and a
matching `VB_Name`), but 20 warnings:

```text
WARN  M_Sales.bas: [ComponentHeader] no ' MODULE: / ' CLASS: component header
WARN  M_Sales.bas:4: [HeaderMissing] CountMatches: header missing PURPOSE, WHY THIS EXISTS, INPUTS, RETURNS, BEHAVIOR, ERROR POLICY, DEPENDENCIES, NOTES, Author line, Updated line
WARN  M_Sales.bas:14: [ContinuationIndent] CountMatches: continuation line indented 0 spaces, expected 4
WARN  M_Sales.bas:7: [SetNothing] CountMatches: local object rng is not set to Nothing after its last Set (line 10)
WARN  M_Sales.bas:5: [DeclareMissing] CountMatches: no DECLARE section for local variables or error handler
WARN  M_Sales.bas:8: [OnErrorInit] CountMatches: On Error GoTo eh is not in INITIALIZE
WARN  M_Sales.bas:18: [ExitProcedure] CountMatches: no Exit Function in EXIT PROCEDURE before eh:
WARN  M_Sales.bas:4: [ParamByVal] CountMatches: parameter Sheet has no ByVal or ByRef
WARN  M_Sales.bas:4: [ParamByVal] CountMatches: parameter ColumnIndex has no ByVal or ByRef
WARN  M_Sales.bas:4: [ParamByVal] CountMatches: parameter SearchText has no ByVal or ByRef
WARN  M_Sales.bas:4: [Scope] CountMatches: no Public, Private or Friend
WARN  M_Sales.bas:9: [NullString] use vbNullString instead of ""
WARN  M_Sales.bas:13: [Separator] statement separator ':' (one statement per line)
WARN  M_Sales.bas:13: [CompareMode] instr without an explicit compare mode
WARN  M_Sales.bas:15: [NextCounter] Next without the counter name
WARN  M_Sales.bas:5: [LocalName] local variable i is not PascalCase
WARN  M_Sales.bas:5: [LocalName] local variable n is not PascalCase
WARN  M_Sales.bas:6: [LocalName] local variable strVal has a Hungarian prefix (str)
WARN  M_Sales.bas:7: [LocalName] local variable rng is not PascalCase
WARN  M_Sales.bas:3: [ConstCase] constant errBlank is not UPPER_SNAKE_CASE
0 error(s)
```

> 💡 The VBE recases keywords (`dim` → `Dim`) when it imports a file, so a
> fresh export rarely shows lower-case keywords. Names are another matter:
> `strVal`, `rng`, `i` and `n` stay as written until someone renames them.

## ✨ After: the same routine in the house style

```vb
Attribute VB_Name = "M_Sales"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_Sales
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the rows of a sales sheet that mention a text
'
' WHY THIS EXISTS
'   The sales report needs the number of rows that name a product
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Scans one column of the used range of a worksheet
'
' ERROR POLICY
'   Public routines raise descriptive runtime errors
'
' DEPENDENCIES
'   Excel object model
'
' NOTES
'   None
'
' UPDATED
'   2026-12-10
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Error numbers - CountMatches
    Private Const SL_ERR_BLANK          As Long = 1             'SearchText is blank


'
'-------------------------------------------------------------------------------
'
'                                   COUNTING
'
'-------------------------------------------------------------------------------
'

Public Function CountMatches( _
    ByVal Sheet As Worksheet, _
    ByVal ColumnIndex As Long, _
    ByVal SearchText As String) As Long
'
'-------------------------------------------------------------------------------
'                                 COUNT MATCHES
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the used rows whose cell in one column contains a text
'
' WHY THIS EXISTS
'   The sales report needs the number of rows that name a product
'
' INPUTS
'   Sheet
'     Worksheet to scan
'
'   ColumnIndex
'     Column of the used range to read, 1-based
'
'   SearchText
'     Text to look for; the comparison is case-sensitive
'
' RETURNS
'   The number of matching rows, 0 when none match
'
' BEHAVIOR
'   Rejects a blank SearchText, then reads the column row by row and prints
'   each match to the Immediate window
'
' ERROR POLICY
'   Raises a descriptive runtime error if:
'     - SearchText is blank
'     - the sheet cannot be read
'
' DEPENDENCIES
'   Excel object model (Worksheet, Range)
'
' NOTES
'   Typical call:
'
'       Debug.Print CountMatches(Sheet1, 2, "Widget")
'
' Author: Jane Doe
' Updated: 2026-12-10
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Sales.CountMatches"

    Dim ScanRange               As Range        'Used range of the sheet
    Dim RowIndex                As Long         'Current row in the used range
    Dim CellText                As String       'Trimmed text of the current cell
    Dim MatchCount              As Long         'Rows that matched so far
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Reject a blank search text
        If Len(SearchText) = 0 Then
            Err.Raise vbObjectError + SL_ERR_BLANK, PROC_NAME, _
                "SearchText cannot be blank"
        End If

'-------------------------------------------------------------------------------
' COUNT MATCHES
'-------------------------------------------------------------------------------
    'Read the used range once
        Set ScanRange = Sheet.UsedRange
    'Count and report the rows that contain the text
        For RowIndex = 1 To ScanRange.Rows.Count
            CellText = Trim$(ScanRange.Cells(RowIndex, ColumnIndex).Value)
            If InStr(1, CellText, SearchText, vbBinaryCompare) > 0 Then
                MatchCount = MatchCount + 1
                Debug.Print "match at row " & RowIndex & _
                    " in column " & ColumnIndex
            End If
        Next RowIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the count
        CountMatches = MatchCount

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the range
        Set ScanRange = Nothing
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Release the range
        Set ScanRange = Nothing
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, "CountMatches failed: " & _
            ErrorDescription

End Function
```

```text
0 error(s)
```

No WARN line either: the formatted module is clean.

## 🧩 What changed, and why behavior is kept

| | Before | After | Rule | Why behavior is kept |
|---|---|---|---|---|
| 🧾 | no comments | component header + procedure header ending with the Author and Updated lines | `ComponentHeader`, `HeaderMissing` | comments only |
| 📏 | no banners | 80-character banners, centered title, UPPERCASE sections | `BannerWidth`, `TitleCenter`, `LabelCase` | comments only |
| 🔓 | `function CountMatches(...)` | `Public Function CountMatches( _` | `Scope` | a procedure without a scope is already `Public` |
| 🔒 | `Sheet As Worksheet` | `ByVal Sheet As Worksheet` | `ParamByVal` | the routine never assigns its parameters, so `ByRef` and `ByVal` act the same |
| 🧱 | declarations and code mixed | `DECLARE`, `INITIALIZE`, `VALIDATE INPUTS`, `COUNT MATCHES`, `RETURN VALUE`, `EXIT PROCEDURE`, `ERROR HANDLER` | `DeclareMissing`, `OnErrorInit`, `ExitProcedure`, `SectionOrder` | same statements, same order |
| ↘️ | everything at column 0 | intent comment at 4, code at 8, 4 more per block | `Indent` | whitespace only |
| ↪️ | continuation at column 0 | continuation 4 spaces right of its statement | `ContinuationIndent` | whitespace only |
| 🔤 | `i`, `n`, `strVal`, `rng` | `RowIndex`, `MatchCount`, `CellText`, `ScanRange` | `LocalName` | local names are invisible to callers |
| 🔠 | `errBlank` | `SL_ERR_BLANK` (project prefix `SL_`) | `ConstCase` | `Private` constant, same value |
| 🔤 | `countmatches = n` | `CountMatches = MatchCount` | none | VBA names are not case-sensitive |
| ✂️ | `Then n = n + 1: Debug.Print ...` | a block `If` with two statements | `Separator` | in a one-line `If`, both statements were already conditional |
| 🔁 | `next` | `Next RowIndex` | `NextCounter` | same loop |
| 🔍 | `instr(strVal, SearchText)` | `InStr(1, CellText, SearchText, vbBinaryCompare)` | `CompareMode` | the module has no `Option Compare Text`, so binary was already the default |
| ⭕ | `SearchText = ""` | `Len(SearchText) = 0` | `NullString` | same test |
| ✂️ | `trim(...)` | `Trim$(...)` | none (`SKILL.md` prefers the `$` variants) | a cell value is never `Null` |
| 🧹 | `rng` never released | `Set ScanRange = Nothing` in `EXIT PROCEDURE` and in the handler | `SetNothing` | releases a reference the routine no longer uses |
| 🧯 | `Err.Raise Err.Number, , ...` | capture `Err.Number` and `Err.Description`, then raise | `ErrorCapture` | same number, same message |

> ⚠️ **One visible change.** Both `Err.Raise` calls now pass `PROC_NAME`
> (`"M_Sales.CountMatches"`) as the source, where the original left it empty
> (VBA then uses the project name). A caller that reads `Err.Source` sees the
> difference. The house style asks for it (`RaiseSource`), and `SKILL.md`
> tells the skill to name such a change rather than slip it in.

What did **not** change: the public name `CountMatches`, its parameter names
(callers may pass them by name), the order of the checks, the strings
`"SearchText cannot be blank"`, `"match at row "` and
`"CountMatches failed: "`, and the error numbers.

---

⬅️ [Installation](Installation) · ➡️ [Checker](Checker)
