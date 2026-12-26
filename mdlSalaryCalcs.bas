Attribute VB_Name = "mdlSalaryCalcs"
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

Private Sub HideEffortRows(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim grid As New clsGrid
    keyword = "Arm_"
    
    ' if user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    ' hide rows on Arm_*
    ' loop through every worksheet in the active workbook
    For Each ws In ActiveWorkbook.Worksheets
        ' UCase makes the search case-insensitive
        If UCase(ws.name) Like "*" & UCase(keyword) & "*" Then
            grid.MapSheet ws
            
            With ws
                If titleNumber < 3 Then .Cells(grid.row_beginEffortSubtotals + 1 + titleNumber, 1).EntireRow.Hidden = True
                .Cells(grid.row_firstAdminEffort + titleNumber * 2, 1).Resize(2).EntireRow.Hidden = True
                .Cells(grid.row_firstTotalEffort + titleNumber, 1).EntireRow.Hidden = True
            End With
        End If
    Next ws
    
    ' hide rows on inv procedures
    If titleNumber < 3 Then
        Set ws = ActiveWorkbook.Worksheets(invProceduresName)
        grid.MapSheet ws
        With ws
            .Rows(grid.row_beginEffortSubtotals + 1 + titleNumber).Hidden = True
        End With
    End If
    
    ' hiding rows on Budget Summary
    HideTitleOnBudgetSummary ActiveWorkbook, titleNumber, True
    
End Sub

Sub HideTitleOnBudgetSummary(wkb As Workbook, titleNumber As Integer, hide As Boolean)
' this sub hides/unhides titles that are disabled/enabled on 'Salary Calculations' sheet
' the algorithm assumes that title names on all arms follow the title names on the template arm

    Dim gridBudgetSummary As New clsGridBudgetSummary
    
    Dim currRow As Integer
    Dim targetTitleName As String, currTitleName As String
    
    gridBudgetSummary.MapSheet wkb
    
    'safety check
    If (gridBudgetSummary.column_directCost = 0 Or _
       gridBudgetSummary.row_effortTemplate = 0 Or _
       gridBudgetSummary.row_firstEffort = 0) Then Exit Sub
    
    currRow = gridBudgetSummary.row_firstEffort + 1
    
    With wkb.Worksheets(budgetSummaryName)
        targetTitleName = .Cells(gridBudgetSummary.row_effortTemplate + titleNumber, gridBudgetSummary.column_directCost)
        
        Do Until currRow >= gridBudgetSummary.row_effortTemplate
            currTitleName = .Cells(currRow, gridBudgetSummary.column_directCost)
            
            If currTitleName = targetTitleName Then
                .Rows(currRow).Hidden = hide
            End If
            
            currRow = currRow + 1
        Loop
    End With

End Sub

Private Sub UnhideEffortRows(titleNumber As Integer)

    Dim ws As Worksheet
    Dim keyword As String
    Dim grid As New clsGrid
    keyword = "Arm_"
    Dim shouldUnhide As Boolean
    
    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    ' Loop through every worksheet in the active workbook
    For Each ws In ActiveWorkbook.Worksheets
        ' UCase makes the search case-insensitive
        If UCase(ws.name) Like "*" & UCase(keyword) & "*" Then
        
            grid.MapSheet ws
        
                
            With ws
            
                'PROCEDURE EFFORT ROWS
                'should unhide when shape either doesn't exists or exists and is in a certain state
                
                If Not Utilities.ShapeExists(ws, btnName_procedureBasedEffort) Then
                    shouldUnhide = True
                ElseIf Utilities.ShapeExists(ws, btnName_procedureBasedEffort) And _
                        ws.Shapes(btnName_procedureBasedEffort).TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort Then
                    shouldUnhide = True
                End If
                
                If shouldUnhide Then
                    If titleNumber < 3 Then
                        .Rows(grid.row_beginEffortSubtotals + 1 + titleNumber).Hidden = False
                        
                        'unhide the header and space row if at least one title is enabled
                        .Rows(grid.row_beginEffortSubtotals).Hidden = False
                        .Rows(grid.row_endEffortSubtotals + 1).Hidden = False
                    End If
                End If
                
                'ADMINISTRATIVE EFFORT ROWS - no restrictions
                .Cells(grid.row_firstAdminEffort + titleNumber * 2, 1).Resize(2).EntireRow.Hidden = False
                
                'TOTAL EFFORT ROWS
                'should unhide when shape either doesn't exists or exists and is in a certain state
                
                'reset variable
                shouldUnhide = False
                
                'total effort row(s)
                If Not Utilities.ShapeExists(ws, btnName_totalEffort) Then
                    shouldUnhide = True
                ElseIf Utilities.ShapeExists(ws, btnName_totalEffort) And _
                        ws.Shapes(btnName_totalEffort).TextFrame2.TextRange.Text = btnHideMsg_totalEffort Then
                    shouldUnhide = True
                End If
                
                If shouldUnhide Then
                    .Rows(grid.row_firstTotalEffort + titleNumber).Hidden = False
                End If
            End With
        End If
    Next ws
    
    ' unhiding rows on inv procedures
    If titleNumber < 3 Then
    
        Set ws = ActiveWorkbook.Worksheets(invProceduresName)
        grid.MapSheet ws
    
        'PROCEDURE EFFORT ROWS
        'should unhide when shape either doesn't exists or exists and is in a certain state
    
        'reset variable
        shouldUnhide = False
    
        If Not Utilities.ShapeExists(ws, btnName_procedureBasedEffort) Then
            shouldUnhide = True
        ElseIf Utilities.ShapeExists(ws, btnName_procedureBasedEffort) And _
                ws.Shapes(btnName_procedureBasedEffort).TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort Then
            shouldUnhide = True
        End If
                    
        If shouldUnhide Then
            With ws
                .Rows(grid.row_beginEffortSubtotals).Hidden = False
                .Rows(grid.row_beginEffortSubtotals + 1 + titleNumber).Hidden = False
            End With
        End If
    End If
    
    ' unhiding rows on Budget Summary
    HideTitleOnBudgetSummary ActiveWorkbook, titleNumber, False
End Sub

Private Sub HideEffortColumns(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim gridInv As New clsGridInvAdmin
    Dim grid As New clsGrid

    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    '1. Hide columns on Invoices Administrative
    Set ws = ActiveWorkbook.Worksheets(invAdminName)
    gridInv.MapSheet ws
    With ws
        .Cells(1, gridInv.column_firstEffort + titleNumber).entireColumn.Hidden = True
    End With
    
    '2. Hide on Arms* and Invoices_Procedures
    If titleNumber < 3 Then
    
        keyword = "Arm_"
        For Each ws In ActiveWorkbook.Worksheets
            ' UCase makes the search case-insensitive
            If UCase(ws.name) Like "*" & UCase(keyword) & "*" Then
                grid.MapSheet ws
                
                With ws
                    .Cells(1, grid.column_piEffort + titleNumber).entireColumn.Hidden = True
                End With
            End If
        Next ws
        
        Set ws = ActiveWorkbook.Worksheets(invProceduresName)
        grid.MapSheet ws
        With ws
            .Cells(1, grid.column_piEffort + titleNumber).entireColumn.Hidden = True
        End With
        
    End If
    
End Sub

Private Sub UnhideEffortColumns(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim gridInv As New clsGridInvAdmin
    Dim grid As New clsGrid
    
    Dim shouldUnhide As Boolean

    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    '1. Hide columns on Invoices Administrative
    Set ws = ActiveWorkbook.Worksheets(invAdminName)
    gridInv.MapSheet ws
    With ws
        .Cells(1, gridInv.column_firstEffort + titleNumber).entireColumn.Hidden = False
    End With
    
    '2. Unhide on Arms*
    If titleNumber < 3 Then
    
        keyword = "Arm_"
        For Each ws In ActiveWorkbook.Worksheets
            ' UCase makes the search case-insensitive
            If UCase(ws.name) Like "*" & UCase(keyword) & "*" Then
                grid.MapSheet ws
                
                'unhide when shape either doesn't exists or exists and is in a certain state
                If Not Utilities.ShapeExists(ws, btnName_procedureBasedEffort) Then
                    shouldUnhide = True
                ElseIf Utilities.ShapeExists(ws, btnName_procedureBasedEffort) And _
                    ws.Shapes(btnName_procedureBasedEffort).TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort Then
                    shouldUnhide = True
                End If
        
                If shouldUnhide Then
                    With ws
                        .Cells(1, grid.column_piEffort + titleNumber).entireColumn.Hidden = False
                    End With
                End If
                
                'reset variable
                shouldUnhide = False
                
            End If
        Next ws
        
        '3. Unhide on Invoices Procedures
        Set ws = ActiveWorkbook.Worksheets(invProceduresName)
        grid.MapSheet ws
        
        'reset variable
        shouldUnhide = False
        
        'unhide when shape either doesn't exists or exists and is in a certain state
        If Not Utilities.ShapeExists(ws, btnName_procedureBasedEffort) Then
            shouldUnhide = True
        ElseIf Utilities.ShapeExists(ws, btnName_procedureBasedEffort) And _
            ws.Shapes(btnName_procedureBasedEffort).TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort Then
            shouldUnhide = True
        End If
        
        If shouldUnhide Then
            With ws
                .Cells(1, grid.column_piEffort + titleNumber).entireColumn.Hidden = False
            End With
        End If
        
    End If
    
End Sub

Sub EnableTitle(ByVal target As Range)
    Dim dropDownRange As Range
    Dim changedCell As Range
    Dim targetRange As Range
    Dim cell As Range
    Dim titleNumber As Integer
    Dim grid As New clsGridSalaryCalcs
    
    grid.MapSheet target.Parent
    
    ' safety check: exit sub if labels macro relies on are not present
    If (grid.row_titleSelection = 0 Or _
        grid.column_firstTitle = 0 Or _
        grid.column_lastTitle = 0 Or _
        grid.row_firstShade = 0 Or _
        grid.row_lastShade = 0 Or _
        grid.row_firstRed = 0 Or _
        grid.row_lastRed = 0) Then Exit Sub

    
    With target.Parent
        ' CONFIGURATION: Defines the dropdown cells
        Set dropDownRange = .Range(.Cells(grid.row_titleSelection, grid.column_firstTitle), _
                                    .Cells(grid.row_titleSelection, grid.column_lastTitle))
    End With
    
    ' Only proceed if the changed cell is one of our dropdowns
    Set changedCell = Intersect(target, dropDownRange)
    
    If Not changedCell Is Nothing Then
        If changedCell.Cells.Count > 1 Then Exit Sub
        
        With target.Parent
            ' Define range that needs to shade/unshade
            Set targetRange = .Range(.Cells(grid.row_firstShade, changedCell.column), .Cells(grid.row_lastShade, changedCell.column))
        End With
        
        ' Calculate tile number from 0 to 8
        titleNumber = changedCell.column - grid.column_firstTitle
        
        Application.ScreenUpdating = False
        
        Select Case UCase(changedCell.value)
            Case "YES"
                
                UnhideEffortRows titleNumber
                UnhideEffortColumns titleNumber
                
                ' 1. CLEAN RESET: Remove crosshatch pattern entirely
                With targetRange.Interior
                    .Pattern = xlPatternSolid
                End With
                
                ' 2. APPLY STANDARD COLORS: Black text, except rows 13-16 are Red
                For Each cell In targetRange
                    If cell.row >= grid.row_firstRed And cell.row <= grid.row_lastRed Then
                        cell.Font.color = RGB(255, 0, 0)     ' Bright Red font
                    Else
                        cell.Font.color = RGB(0, 0, 0)       ' Sharp Black font
                    End If
                Next cell
                
            Case "NO", ""
                
                HideEffortRows titleNumber
                HideEffortColumns titleNumber
                
                ' 1. MASK COLUMN: Apply gray crosshatch pattern
                With targetRange.Interior
                    .Pattern = xlPatternCrissCross
                    .PatternColor = RGB(128, 128, 128)
                End With
                
                ' 2. GRAY OUT TEXT: Make all text a uniform light gray under the pattern
                targetRange.Font.color = RGB(160, 160, 160)
        End Select
        
        Application.ScreenUpdating = True
    End If
End Sub

Function IsTitleEnabled(wkb As Workbook, titleNumber As Integer) As Boolean
'returns true if title is enabled on salary calculations sheet; false otherwise
    
    Dim sh As Worksheet
    Dim grid As New clsGridSalaryCalcs
    
    'check if sheet exists
    If SheetExists(salaryCalcsName, wkb) Then
        Set sh = wkb.Sheets(salaryCalcsName)
        grid.MapSheet sh
        
        'check that labels exist on a sheet, and if they do check if a title is enabled
        If grid.row_titleSelection > 0 And grid.column_firstTitle > 0 Then
            If sh.Cells(grid.row_titleSelection, grid.column_firstTitle + titleNumber).value = "Yes" Then
                IsTitleEnabled = True
            End If
        End If
        
    End If

End Function


