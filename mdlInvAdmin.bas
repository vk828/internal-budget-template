Attribute VB_Name = "mdlInvAdmin"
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

Sub UpdateStrikethrough(ws As Worksheet)
    On Error GoTo SafeExit
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    
    Dim cell As Range
    Dim targetRange As Range
    Dim strikeThroughRange As Range
    Dim patternRange As Range
    Dim isMatch As Boolean
    Dim grid As New clsGridInvAdmin
    
    grid.MapSheet ws
    
    ' Monitored cells are in sponsor fee column C start to end rows
    Set targetRange = Range(ws.Cells(grid.row_start, grid.column_sponsorFee), ws.Cells(grid.row_end, grid.column_sponsorFee))
    
    For Each cell In targetRange
        isMatch = False
        
        If LCase(cell.Value) = "n/a" Or LCase(cell.Value) = "na" Then
            isMatch = True
        End If
        
        ' Target columns C through Z for the current row
        Set patternRange = ws.Range(ws.Cells(cell.row, grid.column_firstEffort), ws.Cells(cell.row, grid.column_feeTableComment))
        
        'Set strikeThroughRange = Union(patternRange, ws.Cells(cell.row, grid.column_intrBdgtFee))
        Set strikeThroughRange = ws.Cells(cell.row, grid.column_intrBdgtFee)     'updated per OCTA request
        
         If isMatch Then
            ' 1. MASK ROW FRAGMENT: Apply gray crosshatch pattern
            With patternRange.Interior
                .Pattern = xlPatternCrissCross
                .PatternColor = RGB(128, 128, 128)
            End With
            ' 2. GRAY OUT TEXT
            patternRange.Font.Color = RGB(160, 160, 160)
            ' 3. STRIKETHROUGH
            strikeThroughRange.Font.Strikethrough = True
        Else
            patternRange.Interior.Pattern = xlPatternSolid
            patternRange.Font.Color = RGB(0, 0, 0)
            strikeThroughRange.Font.Strikethrough = False
        End If
        
        
    Next cell

SafeExit:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub
