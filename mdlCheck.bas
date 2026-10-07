Attribute VB_Name = "mdlCheck"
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
Option Private Module

Sub InsertRowsForCheckCell()

    Dim grid As New clsGrid
    Dim ws As Worksheet
    
    Dim requiredRows As Integer     ' number of rows required to show result of the formula
    Dim availableRows As Integer    ' number of availalbe rows
    
    Dim targetCell As Range
    
    Set ws = ActiveSheet
    grid.MapSheetForCheck ws
    
    ' the code relies on these three labeles. If they are not present, exit sub
    If (grid.row_firstTotalEffort = 0 Or grid.column_onCoreProcedures = 0 Or grid.row_checkCell = 0) Then Exit Sub
    
    ' cell with formula
    Set targetCell = ws.Cells(grid.row_checkCell, grid.column_onCoreProcedures)
    
    requiredRows = CountFormulaRows(targetCell)
    
    ' assume that row_firstTotalEffort is 3 rows below row_checkCell with one empty cell between two sections
    availableRows = grid.row_firstTotalEffort - grid.row_checkCell - 2
        
    If requiredRows = 0 Or requiredRows = availableRows Or availableRows < 1 Then
        Exit Sub
    Else
        Application.ScreenUpdating = False
        Application.Calculation = xlCalculationManual
        Application.EnableEvents = False
        
        ' if there are more than one available rows remove all but 1
        If availableRows > 1 Then targetCell.Offset(1, 0).Resize(availableRows - 1).EntireRow.Delete
        
        'insert rows
        If requiredRows > 1 Then targetCell.Offset(1, 0).Resize(requiredRows - 1).EntireRow.Insert shift:=xlDown

        Application.ScreenUpdating = True
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
        
    End If

End Sub

Private Function CountFormulaRows(ByVal targetCell As Range) As Integer
    Dim ws As Worksheet
    Dim spillRange As Range
    Dim emptyRows As Integer
    
    emptyRows = 500
    
    ' if range is invalid, abandon the function
    If targetCell Is Nothing Then Exit Function
    
    ' pick the first cell of a range; probably not necessary
    Set targetCell = targetCell.Cells(1, 1)
    
    ' if this cell doesn't have a formula, abandon the function
    If Not targetCell.HasFormula Then Exit Function
    
    Set ws = targetCell.Worksheet
        
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    'add rows to enable spill
    targetCell.Offset(1, 0).Resize(emptyRows).EntireRow.Insert shift:=xlDown
    
    'calculate to force the formula to spill
    Application.Calculate
    
    ' Attempt to capture the intended spill range using the "#" operator
    On Error Resume Next
    Set spillRange = ws.Range(targetCell.Address & "#")
    On Error GoTo 0
    
    CountFormulaRows = spillRange.Rows.Count
    
    'delete rows that were added earlier
    targetCell.Offset(1, 0).Resize(emptyRows).EntireRow.Delete
    
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True

End Function
