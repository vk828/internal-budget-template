VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGridInvAdmin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ========================================================================
' Copyright (c) 2026 The Regents of the University of California.
' All rights reserved.
'
' Developed by the Office of Clinical Trial Activation (OCTA)
' University of California, San Francisco.
'
' For permissions or inquiries, please contact the UCSF Office of
' Technology Management or OCTA administration.
' ========================================================================

Option Explicit

Public ws As Worksheet

Public column_sponsorFee As Integer
Public column_intrBdgtFee As Integer
Public column_firstEffort As Integer
Public column_lastEffort As Integer
Public column_sponsorRate As Integer
Public column_costWoInflation As Integer
Public column_budgetRate As Integer
Public column_feeTableComment As Integer

Public row_start As Integer
Public row_end As Integer

' PUBLIC METHOD: Sets up the worksheet and runs the lookup assignments
Public Sub MapSheet(targetSheet As Worksheet)
    
    Set ws = targetSheet

    column_sponsorFee = FindColumn(ws, "Sponsor Fee")
    column_intrBdgtFee = FindColumn(ws, "Intr Bdgt Fee")
    column_firstEffort = FindColumn(ws, "First Effort")
    column_lastEffort = FindColumn(ws, "Last Effort")
    column_sponsorRate = FindColumn(ws, "Sponsor Rate")
    column_costWoInflation = FindColumn(ws, "Cost wo Inflation")
    column_budgetRate = FindColumn(ws, "Budget Rate")
    column_feeTableComment = FindColumn(ws, "Fee Table Comment")
    
    row_start = FindRow(ws, "Start")
    row_end = FindRow(ws, "End")
    
End Sub

Private Function FindRow(ws As Worksheet, target As String) As Integer
    ' Function looks for a target text within the first column from row 1 to row 250
    ' and returns the row number or 0 if not found (works on hidden rows)
    Dim searchRange As Range
    Dim matchResult As Variant
    
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(250, 1))
    
    ' Application.Match bypasses hidden row restrictions entirely
    matchResult = Application.Match(target, searchRange, 0)
    
    ' If match finds nothing, it returns an error value
    If IsError(matchResult) Then
        FindRow = 0
    Else
        FindRow = CInt(matchResult)
    End If
End Function

Private Function FindColumn(ws As Worksheet, target As String) As Integer
    ' Looks for target text within first row from column A(1) to column CV(100)
    ' Works perfectly even if columns are hidden
    ' Returns column number, or 0 if target is not found
    Dim searchRange As Range
    Dim matchResult As Variant
    
    ' Define the 1,000 column search range across row 1
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(1, 100))
    
    ' Application.Match bypasses column visibility restrictions
    matchResult = Application.Match(target, searchRange, 0)
    
    ' Assign output: return column index if found, else 0
    If IsError(matchResult) Then
        FindColumn = 0
    Else
        FindColumn = CInt(matchResult)
    End If
End Function
