VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGridBudgetSummary"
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

'fields from Oncore Billing Grid
Public rng_pCaNumber As Range
Public rng_accrualGoal As Range
Public rng_protocolVersion As Range
Public rng_oncoreNumber As Range
Public rng_pi As Range
Public rng_sponsor As Range
Public rng_shortTitle As Range

'other field(s)
Public rng_startDate As Range

'dropdowns
Public rng_dropdown1 As Range   'Funding/Study Type:
Public rng_dropdown2 As Range   'Unit:
Public rng_dropdown3 As Range   'Subunit (if applicable):
Public rng_dropdown4 As Range   'Location:
Public rng_dropdown5 As Range   'Department:
Public rng_dropdown6 As Range   'Budget Type:
Public rng_dropdown7 As Range   'Site Committee:

'rows
Public row_firstCost As Integer
Public row_costTemplate As Integer
Public row_firstEffort As Integer
Public row_effortTemplate As Integer

'columns
Public column_armName As Integer
Public column_directCost As Integer
Public column_effort As Integer
Public column_totalCost As Integer

' PUBLIC METHOD: Sets up the worksheet and runs the lookup assignments
Public Sub MapSheet(wkb_template As Workbook)
    
    Set ws = wkb_template.Worksheets(budgetSummaryName)
    
    Set rng_oncoreNumber = ws.Range("D10")
    Set rng_pCaNumber = ws.Range("D13")
    Set rng_sponsor = ws.Range("D14")
    Set rng_protocolVersion = ws.Range("D16")
    Set rng_shortTitle = ws.Range("D8")
    
    Set rng_startDate = ws.Range("F16")
    Set rng_accrualGoal = ws.Range("F19")
    
    Set rng_pi = FindRange("Funding Type", "Direct Cost")
    Set rng_dropdown1 = FindRange("Funding Type", "Effort")
    Set rng_dropdown2 = FindRange("Unit", "Effort")
    Set rng_dropdown3 = FindRange("Subunit", "Effort")
    Set rng_dropdown4 = FindRange("Location", "Effort")
    Set rng_dropdown5 = FindRange("Department", "Effort")
    Set rng_dropdown6 = FindRange("Budget Type", "Direct Cost")
    Set rng_dropdown7 = FindRange("Site Committee", "Direct Cost")
    
    row_firstCost = FindRow(ws, "First Cost Row")
    row_costTemplate = FindRow(ws, "Cost Template Row")
    row_firstEffort = FindRow(ws, "First Effort Row")
    row_effortTemplate = FindRow(ws, "Effort Template Block")
    
    'columns
    column_armName = FindColumn(ws, "Arm Name")
    column_directCost = FindColumn(ws, "Direct Cost")
    column_totalCost = FindColumn(ws, "Total Cost")
    column_effort = FindColumn(ws, "Effort")
    
End Sub

Private Function FindRange(labelRow As String, labelColumn As String) As Range

    Dim row As Integer
    Dim column As Integer
    
    row = FindRow(ws, labelRow)
    column = FindColumn(ws, labelColumn)
    
    ' check if labels are found
    If (row = 0 Or column = 0) Then Exit Function
    
    Set FindRange = ws.Cells(row, column)

End Function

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


