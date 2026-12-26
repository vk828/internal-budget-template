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
' this sub makes sure there are exactly enough rows to show all rows populated by 'check' formula

    Dim grid As New clsGrid
    Dim ws As Worksheet
    
    Dim requiredRows As Integer     ' number of rows required to show result of the formula
    Dim availableRows As Integer    ' number of availalbe rows
    
    Dim targetCell As Range
    
    Set ws = ActiveSheet
    grid.MapSheet ws
    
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
        Utilities.TurnOffBackground
        
        ' if there are more than one available rows remove all but 1
        If availableRows > 1 Then targetCell.Offset(1, 0).Resize(availableRows - 1).EntireRow.Delete
        
        'insert rows
        If requiredRows > 1 Then targetCell.Offset(1, 0).Resize(requiredRows - 1).EntireRow.Insert Shift:=xlDown

        Utilities.TurnOnBackground
    End If

End Sub

Private Function CountFormulaRows(ByVal targetCell As Range) As Integer
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim emptyRows As Long
    
    On Error GoTo CleanUp
    emptyRows = 500
    
    If targetCell Is Nothing Then Exit Function
    Set targetCell = targetCell.Cells(1, 1)
    If Not targetCell.HasFormula Then Exit Function
    
    Set ws = targetCell.Worksheet
    Utilities.TurnOffBackground
    
    ' 1. Clear standard worksheet filter if active
    If ws.FilterMode Then
        ws.ShowAllData
    End If
    
    ' 2. Clear any Excel Table (ListObject) filters on the sheet if active
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then
            If lo.AutoFilter.FilterMode Then
                lo.AutoFilter.ShowAllData
            End If
        End If
    Next lo
    
    ' 3. Add rows to enable spill
    targetCell.Offset(1, 0).Resize(emptyRows).EntireRow.Insert Shift:=xlDown
    
    ' 4. Force calculation so dynamic arrays spill
    Application.Calculate
    
    ' 5. Read spill height safely
    If targetCell.HasSpill Then
        CountFormulaRows = targetCell.SpillingToRange.Rows.Count
    ElseIf Not IsError(targetCell.value) Then
        CountFormulaRows = 1
    Else
        CountFormulaRows = 0
    End If
    
    ' 6. Delete the exact 500 temporary rows
    targetCell.Offset(1, 0).Resize(emptyRows).EntireRow.Delete

CleanUp:
    If Err.Number <> 0 Then
        Debug.Print "CountFormulaRows Error " & Err.Number & ": " & Err.Description
    End If
    Utilities.TurnOnBackground
End Function

Function CheckForSpillError(cell As Range) As Boolean
    ' Step 1: Ensure the cell actually contains an error to prevent a Type Mismatch crash
    If IsError(cell.value) Then
        ' Step 2: Check if that error is specifically a #SPILL! error
        If cell.value = CVErr(xlErrSpill) Then
            CheckForSpillError = True
            Exit Function
        End If
    End If
    
    ' Default return value if it's not a #SPILL! error
    CheckForSpillError = False
End Function
