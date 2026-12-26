VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UF_Login 
   Caption         =   "Sign in"
   ClientHeight    =   1800
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   3600
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UF_Login"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'
'-------------------------------------------------------------------------------
' CLASS: UF_Login
'-------------------------------------------------------------------------------
' PURPOSE
'   Asks for a user name and reports whether it was accepted
'
' WHY THIS EXISTS
'   The prompt and its validation belong together
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Shows two fields and one button; the button validates the name
'
' ERROR POLICY
'   Validation failures are shown to the user, not raised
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
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mAccepted                   As Boolean              'True after a valid sign-in


'
'-------------------------------------------------------------------------------
'
'                                    EVENTS
'
'-------------------------------------------------------------------------------
'

Private Sub cmd_Ok_Click()

'
'-------------------------------------------------------------------------------
'                                   CLICK OK
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the typed name and closes the form
'
' WHY THIS EXISTS
'   The click is the only entry point
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Accepts a non-blank name and hides the form
'
' ERROR POLICY
'   A blank name is reported in a message box
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   Event handler: the underscore name is set by the designer
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "UF_Login.cmd_Ok_Click"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a blank name
        If Len(Trim$(Me.txt_Name.Value)) = 0 Then
            MsgBox "Type a name", vbExclamation
            Exit Sub
        End If
    'Accept the name and close
        mAccepted = True
        Me.Hide

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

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

End Sub
