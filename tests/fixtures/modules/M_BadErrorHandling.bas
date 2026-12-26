Attribute VB_Name = "M_BadErrorHandling"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_BadErrorHandling
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes invoice totals for a small shop
'
' WHY THIS EXISTS
'   Totals were computed in three places with three different roundings
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Manages:
'     - the tax rate in effect
'     - line totals and invoice totals
'
' ERROR POLICY
'   Public routines raise descriptive runtime errors unless explicitly documented as best-effort
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   Invented example for the regression fixtures
'   Prices are in whole cents to avoid rounding drift
'
' UPDATED
'   2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const INV_DEFAULT_RATE      As Double = 0.2         'Tax rate used when none is set
    Private Const INV_MAX_LINES         As Long = 500           'Most lines on one invoice

    'Error numbers
    Private Const INV_ERR_NO_LINES      As Long = 2001          'Invoice has no lines
    Private Const INV_ERR_TOO_MANY      As Long = 2002          'Invoice has too many lines

'-------------------------------------------------------------------------------
' PUBLIC ENUMS
'-------------------------------------------------------------------------------
    Public Enum INV_Rounding
        INV_RoundNearest = 0                                    'Round half up
        INV_RoundDown = 1                                       'Always round down
    End Enum

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mINV_Rate                   As Double               'Current tax rate, zero for default


'
'-------------------------------------------------------------------------------
'
'                                INVOICE TOTALS
'
'-------------------------------------------------------------------------------
'

Public Function M_Invoice_Total( _
    ByRef LineCents() As Long, _
    Optional ByVal Mode As INV_Rounding = INV_RoundNearest) As Long
'
'-------------------------------------------------------------------------------
'                             COMPUTE INVOICE TOTAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the invoice total in cents, tax included
'
' WHY THIS EXISTS
'   One validated place for the sum and the tax
'
' INPUTS
'   LineCents
'     Price of each line in cents, 1-based
'
'   Mode
'     Optional rounding mode
'       - INV_RoundNearest   (default)
'       - INV_RoundDown
'
' RETURNS
'   The total in cents
'
' BEHAVIOR
'   Sums the lines, applies the tax rate and rounds
'
' ERROR POLICY
'   Raises a descriptive runtime error if:
'     - there are no lines
'     - there are more lines than INV_MAX_LINES
'
' DEPENDENCIES
'   M_Invoice_GetRate
'
' NOTES
'   Typical call: Debug.Print M_Invoice_Total(Lines)
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BadErrorHandling.M_Invoice_Total"

    Dim Index                   As Long         'Line counter
    Dim Cache                   As Collection   'Lookup cache
    Dim SubTotal                As Double       'Sum of the lines
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable controlled error handling
        Debug.Print "start"

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Enable error handling late
        On Error GoTo ErrorHandler
    'Reject an empty invoice
        If UBound(LineCents) < LBound(LineCents) Then
            Err.Raise vbObjectError + INV_ERR_NO_LINES, PROC_NAME, _
                "The invoice has no lines"
        End If
    'Reject an invoice with too many lines
        If UBound(LineCents) - LBound(LineCents) + 1 > INV_MAX_LINES Then
            Err.Raise vbObjectError + INV_ERR_TOO_MANY, PROC_NAME, _
                "The invoice has too many lines"
        End If

'-------------------------------------------------------------------------------
' SUM LINES
'-------------------------------------------------------------------------------
    'Create the cache
        Set Cache = New Collection
    'Add every line
        For Index = LBound(LineCents) To UBound(LineCents)
            SubTotal = SubTotal + LineCents(Index)
        Next Index

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Apply the tax rate
        SubTotal = SubTotal * (1 + M_Invoice_GetRate())
    'Round as requested
        If Mode = INV_RoundDown Then
            M_Invoice_Total = Int(SubTotal)
        Else
            M_Invoice_Total = CLng(SubTotal)
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Exit before the error handler
        Debug.Print "done"

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Report the failure
        Debug.Print "failed"
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, "Total", "Total could not be computed: " & ErrorDescription

End Function

Public Sub M_Invoice_SetRate(ByVal Rate As Double)

'
'-------------------------------------------------------------------------------
'                                 SET TAX RATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the tax rate used by the totals
'
' INPUTS
'   Rate
'     Rate between 0 and 1, for example 0.2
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
' SET
'-------------------------------------------------------------------------------
    'Store the rate
        mINV_Rate = Rate

End Sub

Private Function M_Invoice_GetRate() As Double

'
'-------------------------------------------------------------------------------
'                               RESOLVE TAX RATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the tax rate in effect
'
' RETURNS
'   The configured rate, or INV_DEFAULT_RATE when none is set
'
' Author: Jane Doe
' Updated: 2026-01-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESOLVE
'-------------------------------------------------------------------------------
    'Use the default when nothing is configured
        If mINV_Rate = 0 Then
            M_Invoice_GetRate = INV_DEFAULT_RATE
        Else
            M_Invoice_GetRate = mINV_Rate
        End If

End Function
