Attribute VB_Name = "M_BadLineEndings"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_BadLineEndings
'-------------------------------------------------------------------------------
' PURPOSE
'   Small text helpers for labels and file names
'
' WHY THIS EXISTS
'   The same three checks were copied into several workbooks
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Offers:
'     - a case-insensitive contains test
'     - a label kind lookup
'     - a safe file-name builder
'
' ERROR POLICY
'   Public routines return a value and do not raise unless documented
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   Invented example for the regression fixtures
'
' UPDATED
'   2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const STR_DEFAULT_KIND      As String = "Other"       'Kind used for an unknown code
    Private Const STR_MAX_LABEL         As Long = 40              'Longest accepted label


'
'-------------------------------------------------------------------------------
'
'                                 TEXT HELPERS
'
'-------------------------------------------------------------------------------
'

Public Function M_Strings_Contains( _
    ByVal Text As String, _
    ByVal Part As String) As Boolean
'
'-------------------------------------------------------------------------------
'                                 CONTAINS TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Text contains Part, ignoring case
'
' INPUTS
'   Text
'     Text to search
'
'   Part
'     Text to look for
'
' RETURNS
'   True when Part is found
'
' ERROR POLICY
'   None
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' SEARCH
'-------------------------------------------------------------------------------
    'Search without regard to case
        M_Strings_Contains = (InStr(1, Text, Part, vbTextCompare) > 0)

End Function

Public Function M_Strings_Kind(ByVal Code As Long) As String

'
'-------------------------------------------------------------------------------
'                                  LABEL KIND
'-------------------------------------------------------------------------------
' PURPOSE
'   Maps a numeric code to a label kind
'
' WHY THIS EXISTS
'   The mapping was copied into several workbooks
'
' INPUTS
'   Code
'     1 for a heading, 2 for a note
'
' RETURNS
'   The kind, or STR_DEFAULT_KIND for an unknown code
'
' BEHAVIOR
'   Looks the code up in a Select Case
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   Codes above 2 are reserved
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BadLineEndings.M_Strings_Kind"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' LOOK UP
'-------------------------------------------------------------------------------
    'Choose the kind
        Select Case Code
            Case 1
                M_Strings_Kind = "Heading"
            Case 2
                M_Strings_Kind = "Note"
            Case Else
                M_Strings_Kind = STR_DEFAULT_KIND
        End Select

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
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
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, "Operation failed: " & ErrorDescription

End Function

Private Function M_Strings_IsLong(ByVal Text As String) As Boolean

'
'-------------------------------------------------------------------------------
'                                 LABEL LENGTH
'-------------------------------------------------------------------------------
' PURPOSE
'   Tells whether a label is longer than the accepted maximum
'
' RETURNS
'   True when Text is longer than STR_MAX_LABEL
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Compare the trimmed length with the maximum
        M_Strings_IsLong = (Len(Trim$(Text)) > STR_MAX_LABEL)

End Function
