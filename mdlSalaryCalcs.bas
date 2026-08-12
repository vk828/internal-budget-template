Attribute VB_Name = "mdlSalaryCalcs"
Option Explicit

Private Sub HideAdminRows(titleNumber As Integer)
    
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
                .Cells(grid.row_firstAdminEffort + titleNumber * 3, 1).Resize(3).EntireRow.Hidden = True
            End With
        End If
    Next ws
    
End Sub

Private Sub HideEffortColumn(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim grid As New clsGridInvAdmin
    
    keyword = "Invoices_Administrative"
    
    Set ws = ActiveWorkbook.Worksheets(keyword)
    
    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    grid.MapSheet ws
    With ws
        .Cells(1, grid.column_firstEffort + titleNumber).EntireColumn.Hidden = True
    End With
    
End Sub

Private Sub UnhideAdminRows(titleNumber As Integer)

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
                .Cells(grid.row_firstAdminEffort + titleNumber * 3, 1).Resize(3).EntireRow.Hidden = False
            End With
        End If
    Next ws

End Sub

Private Sub UnhideEffortColumn(titleNumber As Integer)
    
    Dim ws As Worksheet
    Dim keyword As String
    Dim grid As New clsGridInvAdmin
    
    keyword = "Invoices_Administrative"
    
    Set ws = ActiveWorkbook.Worksheets(keyword)
    
    ' If user added more titles, do nothing
    If titleNumber > 8 Then Exit Sub
    
    grid.MapSheet ws
    With ws
        .Cells(1, grid.column_firstEffort + titleNumber).EntireColumn.Hidden = False
    End With
    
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
                
                ' unhide admin rows on 'Arm...' sheets
                UnhideAdminRows titleNumber
                
                ' unhide effort column on 'Invoices_Administrative' sheet
                UnhideEffortColumn titleNumber
                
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
                
                ' hide admin rows on 'Arm...' sheets
                HideAdminRows titleNumber
                
                ' hide effort column on 'Invoices_Administrative' sheet
                HideEffortColumn titleNumber
                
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

