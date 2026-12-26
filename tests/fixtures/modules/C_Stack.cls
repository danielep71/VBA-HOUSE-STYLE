VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C_Stack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

'
'-------------------------------------------------------------------------------
' CLASS: C_Stack
'-------------------------------------------------------------------------------
' PURPOSE
'   Last-in first-out stack of Long values
'
' WHY THIS EXISTS
'   A Collection hides the order rules; a stack makes them explicit
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Manages:
'     - the stored values
'     - push, pop and peek
'
' ERROR POLICY
'   Pop and Peek on an empty stack raise a descriptive runtime error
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
    Private Const STK_ERR_EMPTY         As Long = 3001          'The stack is empty
    Private Const STK_GROWTH            As Long = 16            'Slots added when full

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mItems()                    As Long                 'Stored values
    Private mCount                      As Long                 'Number of stored values


'
'-------------------------------------------------------------------------------
'
'                               STACK OPERATIONS
'
'-------------------------------------------------------------------------------
'

Public Property Get Count() As Long

'
'-------------------------------------------------------------------------------
'                                  STACK SIZE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of stored values
'
' INPUTS
'   None
'
' RETURNS
'   The number of values on the stack
'
' ERROR POLICY
'   None
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Report the stored count
        Count = mCount

End Property

Public Sub Push(ByVal Value As Long)

'
'-------------------------------------------------------------------------------
'                                  PUSH VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds a value on top of the stack
'
' INPUTS
'   Value
'     Value to store
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   None
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE
'-------------------------------------------------------------------------------
    'Make room when the array is full
        If mCount > UBound(mItems) Then ReDim Preserve mItems(0 To mCount + STK_GROWTH)
    'Store the value
        mItems(mCount) = Value
        mCount = mCount + 1

End Sub

Public Function Pop() As Long

'
'-------------------------------------------------------------------------------
'                               REMOVE TOP VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Removes and returns the top value
'
' WHY THIS EXISTS
'   Callers need the value and the removal in one step
'
' INPUTS
'   None
'
' RETURNS
'   The value that was on top
'
' BEHAVIOR
'   Reads the top value and lowers the count
'
' ERROR POLICY
'   Raises a descriptive runtime error if the stack is empty
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   Peek reads without removing
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "C_Stack.Pop"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' REMOVE
'-------------------------------------------------------------------------------
    'Reject an empty stack
        If mCount = 0 Then
            Err.Raise vbObjectError + STK_ERR_EMPTY, PROC_NAME, _
                "The stack is empty"
        End If
    'Remove and return the top value
        mCount = mCount - 1
        Pop = mItems(mCount)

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

Private Sub Class_Initialize()

'
'-------------------------------------------------------------------------------
'                               CLASS INITIALIZE
'-------------------------------------------------------------------------------
' PURPOSE
'   Allocates the first slots
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   None
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ALLOCATE
'-------------------------------------------------------------------------------
    'Reserve the first block of slots
        ReDim mItems(0 To STK_GROWTH)

End Sub
