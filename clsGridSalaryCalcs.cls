VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGridSalaryCalcs"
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

Public column_firstTitle As Integer
Public column_lastTitle As Integer
Public row_titleSelection As Integer
Public row_firstShade As Integer
Public row_lastShade As Integer
Public row_firstRed As Integer
Public row_lastRed As Integer
Public row_billableHours As Integer

' PUBLIC METHOD: Sets up the worksheet and runs the lookup assignments
Public Sub MapSheet(targetSheet As Worksheet)
    
    Set ws = targetSheet
    
    column_firstTitle = FindColumn(ws, "First Title")
    column_lastTitle = FindColumn(ws, "Last Title")
    row_titleSelection = FindRow(ws, "Enable Title")
    row_firstShade = FindRow(ws, "Start Shade")
    row_lastShade = FindRow(ws, "End Shade")
    row_firstRed = FindRow(ws, "Start Red Font")
    row_lastRed = FindRow(ws, "End Red Font")
    row_billableHours = FindRow(ws, "Billable Hours")
    
End Sub

Private Function FindRow(ws As Worksheet, target As String) As Integer
    ' Function looks for a target text within the first column from row 1 to row 500
    ' and returns the row number or 0 if not found (works on hidden rows)
    Dim searchRange As Range
    Dim matchResult As Variant
    
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(500, 1))
    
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
    ' Looks for target text within row 1 (columns A to ALL)
    ' Works perfectly even if columns are hidden
    ' Returns column number, or 0 if target is not found
    Dim searchRange As Range
    Dim matchResult As Variant
    
    ' Define the 1,000 column search range across row 1
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(1, 1000))
    
    ' Application.Match bypasses column visibility restrictions
    matchResult = Application.Match(target, searchRange, 0)
    
    ' Assign output: return column index if found, else 0
    If IsError(matchResult) Then
        FindColumn = 0
    Else
        FindColumn = CInt(matchResult)
    End If
End Function


