Attribute VB_Name = "mdlSalaryCalcs"
Option Explicit

Private Sub HideEffortRows(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim grid As New clsGrid
    keyword = "Arm"
    
    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    ' Loop through every worksheet in the active workbook
    For Each ws In ActiveWorkbook.Worksheets
        ' UCase makes the search case-insensitive
        If UCase(ws.Name) Like "*" & UCase(keyword) & "*" Then
            grid.MapSheet ws
            
            With ws
                If titleNumber < 3 Then .Cells(grid.row_beginEffortSubtotals + 1 + titleNumber, 1).EntireRow.Hidden = True
                .Cells(grid.row_firstAdminEffort + titleNumber * 2, 1).Resize(2).EntireRow.Hidden = True
                .Cells(grid.row_firstTotalEffort + titleNumber, 1).EntireRow.Hidden = True
            End With
        End If
    Next ws
    
End Sub

Private Sub UnhideEffortRows(titleNumber As Integer)

    Dim ws As Worksheet
    Dim keyword As String
    Dim grid As New clsGrid
    keyword = "Arm"
    
    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    ' Loop through every worksheet in the active workbook
    For Each ws In ActiveWorkbook.Worksheets
        ' UCase makes the search case-insensitive
        If UCase(ws.Name) Like "*" & UCase(keyword) & "*" Then
            grid.MapSheet ws
            
            With ws
                If titleNumber < 3 Then .Cells(grid.row_beginEffortSubtotals + 1 + titleNumber, 1).EntireRow.Hidden = False
                .Cells(grid.row_firstAdminEffort + titleNumber * 2, 1).Resize(2).EntireRow.Hidden = False
                .Cells(grid.row_firstTotalEffort + titleNumber, 1).EntireRow.Hidden = False
            End With
        End If
    Next ws

End Sub

Private Sub HideEffortColumns(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim gridInv As New clsGridInvAdmin
    Dim grid As New clsGrid

    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    '1. Hide columns on Invoices Administrative
    keyword = "Invoices_Administrative"
    Set ws = ActiveWorkbook.Worksheets(keyword)
    gridInv.MapSheet ws
    With ws
        .Cells(1, gridInv.column_firstEffort + titleNumber).EntireColumn.Hidden = True
    End With
    
    '2. Hide on Arms* and Invoices_Procedures
    If titleNumber < 3 Then
    
        keyword = "Arm"
        For Each ws In ActiveWorkbook.Worksheets
            ' UCase makes the search case-insensitive
            If UCase(ws.Name) Like "*" & UCase(keyword) & "*" Then
                grid.MapSheet ws
                
                With ws
                    .Cells(1, grid.column_piEffort + titleNumber).EntireColumn.Hidden = True
                End With
            End If
        Next ws
        
        keyword = "Invoices_Procedures"
        Set ws = ActiveWorkbook.Worksheets(keyword)
        grid.MapSheet ws
        With ws
            .Cells(1, grid.column_piEffort + titleNumber).EntireColumn.Hidden = True
        End With
        
    End If
    
End Sub

Private Sub UnhideEffortColumns(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim gridInv As New clsGridInvAdmin
    Dim grid As New clsGrid

    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    '1. Hide columns on Invoices Administrative
    keyword = "Invoices_Administrative"
    Set ws = ActiveWorkbook.Worksheets(keyword)
    gridInv.MapSheet ws
    With ws
        .Cells(1, gridInv.column_firstEffort + titleNumber).EntireColumn.Hidden = False
    End With
    
    '2. Hide on Arms* and Invoices_Procedures
    If titleNumber < 3 Then
    
        keyword = "Arm"
        For Each ws In ActiveWorkbook.Worksheets
            ' UCase makes the search case-insensitive
            If UCase(ws.Name) Like "*" & UCase(keyword) & "*" Then
                grid.MapSheet ws
                
                With ws
                    .Cells(1, grid.column_piEffort + titleNumber).EntireColumn.Hidden = False
                End With
            End If
        Next ws
        
        keyword = "Invoices_Procedures"
        Set ws = ActiveWorkbook.Worksheets(keyword)
        grid.MapSheet ws
        With ws
            .Cells(1, grid.column_piEffort + titleNumber).EntireColumn.Hidden = False
        End With
        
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
            Set targetRange = .Range(.Cells(grid.row_firstShade, changedCell.Column), .Cells(grid.row_lastShade, changedCell.Column))
        End With
        
        ' Calculate tile number from 0 to 8
        titleNumber = changedCell.Column - grid.column_firstTitle
        
        Application.ScreenUpdating = False
        
        Select Case UCase(changedCell.Value)
            Case "YES"
                
                UnhideEffortRows titleNumber
                UnhideEffortColumns titleNumber
                
                ' 1. CLEAN RESET: Remove crosshatch pattern entirely
                With targetRange.Interior
                    .Pattern = xlPatternSolid
                End With
                
                ' 2. APPLY STANDARD COLORS: Black text, except rows 13-16 are Red
                For Each cell In targetRange
                    If cell.Row >= grid.row_firstRed And cell.Row <= grid.row_lastRed Then
                        cell.Font.Color = RGB(255, 0, 0)     ' Bright Red font
                    Else
                        cell.Font.Color = RGB(0, 0, 0)       ' Sharp Black font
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
                targetRange.Font.Color = RGB(160, 160, 160)
        End Select
        
        Application.ScreenUpdating = True
    End If
End Sub

Function IsTitleEnabled(titleNumber As Integer) As Integer
'returns 1 only if title is enabled on salary calculations sheet; 0 otherwise
    
    Dim sheetName As String
    Dim sh As Worksheet
    Dim grid As New clsGridSalaryCalcs
    
    sheetName = "Salary Calculations"
    IsTitleEnabled = 0
    
    'check if sheet exists
    If SheetExists(sheetName) Then
        Set sh = ActiveWorkbook.Sheets(sheetName)
        grid.MapSheet sh
        
        'check that labels exist on a sheet, and if they do check if a title is enabled
        If grid.row_titleSelection > 0 And grid.column_firstTitle > 0 Then
            If sh.Cells(grid.row_titleSelection, grid.column_firstTitle + titleNumber).Value = "Yes" Then
                IsTitleEnabled = 1
            End If
        End If
        
    End If

End Function
