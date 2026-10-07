Attribute VB_Name = "Utilities"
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

Option Explicit ' Force explicit variable declaration
Option Private Module

Function SheetExists(sheetName As String, Optional wb As Workbook) As Boolean
    Dim ws As Worksheet
    
    ' Default to the active workbook if none is specified
    If wb Is Nothing Then Set wb = ActiveWorkbook
    
    On Error Resume Next
    Set ws = wb.Sheets(sheetName)
    On Error GoTo 0
    
    SheetExists = Not ws Is Nothing
End Function

Function ShapeExists(ws As Worksheet, shapeName As String) As Boolean
' checks if a shape exists on a sheet; returns true/false

    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0
    
    If shp Is Nothing Then
        ShapeExists = False
    Else
        ShapeExists = True
    End If

End Function

Sub UpdateShapeText(ByVal ws As Worksheet, ByVal shapeName As String, ByVal newText As String)
    If ShapeExists(ws, shapeName) Then
        ws.Shapes(shapeName).TextFrame2.TextRange.Text = newText
    End If
End Sub

Sub TurnOffBackground()
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    Application.EnableEvents = False

End Sub

Sub TurnOnBackground()
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
End Sub

Sub RebuildTargetWorkbookDependencies()
    ' 1. Flags the workbook to discard its current dependency tree
    '    and calculation chain during its next calculation cycle.
    ThisWorkbook.ForceFullCalculation = True
    
    ' 2. Immediately trigger the calculation to execute the rebuild
    Application.Calculate
    
    ' 3. Best Practice: Reset it back to False so Excel resumes standard
    '    "smart" partial updates during normal data entry later.
    ThisWorkbook.ForceFullCalculation = False
End Sub

Function TryOpenBillingGrid() As Boolean

    Dim source                 As String
    'Opening Source file from location
    'Logic updated to determine OS is Win or Mac then use appropriate method for select file dialogue
    If Not Application.OperatingSystem Like "*Mac*" Then
        ' Is Windows.
        source = Application.GetOpenFilename("Excel-files,*.xlsx", 1, "Select the Source file", "Open", False)
        If source = "False" Then Exit Function
    Else
        ' Is a Mac and will test if running Excel 2011 or higher.
        If Val(Application.Version) > 16 Then
            source = Budget_macro_Select_File_Or_Files_Mac
            If source = "" Or source = "False" Then Exit Function
            
            source = Replace(source, ":", "/")
            source = Replace(source, "Macintosh HD", "")
        ElseIf Val(Application.Version) > 14 Then
            source = Budget_macro_Select_File_Or_Files_Mac
            If source = "" Or source = "False" Then Exit Function
        End If
    End If
    
    Workbooks.Open source
    TryOpenBillingGrid = True

End Function

'this function removes footnotes from cells of a provided range
Sub RemoveFootnotes(userRange As Range)

    Dim currCell                As Range
    Dim textLengthCounter       As Integer
    Dim writeValueFlag          As Boolean

    writeValueFlag = False
    
    For Each currCell In userRange
        If currCell.Value <> "" Then
            textLengthCounter = Len(currCell.Value)
                Do While textLengthCounter > 0 And currCell.Characters(textLengthCounter, 1).Font.Superscript = True
                    textLengthCounter = textLengthCounter - 1
                    writeValueFlag = True
                Loop
            If writeValueFlag Then
                currCell.Value = Left(currCell.Value, textLengthCounter)
                writeValueFlag = False
            End If
            
        End If
    Next

End Sub

'this function trims/removes spaces leading to or after text in cells
Sub TrimProcedureDescriptons(userRange As Range)

    Dim currCell                As Range
    
    For Each currCell In userRange
        currCell.Value = Application.WorksheetFunction.Trim(Application.WorksheetFunction.Clean(currCell.Value))
    Next

End Sub

Function FindLastRow(entireColumn As Range) As Integer
' Pass an entire column (e.g., Columns("A") or Columns(1)). The function finds the last used data row
' in that column first, then returns the row number directly above the first cell containing '(INV)'.
' If '(INV)' is not found, it returns the absolute last used row of that column.

    Dim ws As Worksheet
    Dim colIndex As Long
    Dim lastUsedRow As Long
    Dim scanRange As Range
    Dim cell As Range
    Dim foundCell As Range
    
    Set ws = entireColumn.Worksheet
    
    ' 1. Get the numeric index of the column directly from the passed range
    colIndex = entireColumn.column
    
    ' 2. Find the absolute last used data row using the numeric column index
    lastUsedRow = ws.Cells(ws.Rows.Count, colIndex).End(xlUp).row
    
    ' Edge case: If the column is completely empty, return 1 and exit
    If lastUsedRow = 1 And ws.Cells(1, colIndex).Value2 = "" Then
        FindLastRow = 1
        Exit Function
    End If
    
    ' 3. Define the optimized subset range to search using pure numeric Cells references
    Set scanRange = ws.Range(ws.Cells(1, colIndex), ws.Cells(lastUsedRow, colIndex))
    
    ' 4. Loop through the bounded cells (includes hidden rows)
    For Each cell In scanRange
        If Not IsError(cell.Value2) Then
            
            ' InStr searches for "(inv)" anywhere inside the text (case-insensitive)
            If InStr(1, cell.Value2, "(inv)", vbTextCompare) > 0 Then
                Set foundCell = cell
                Exit For ' Stop at the very first occurrence
            End If
            
        End If
    Next cell
    
    ' 5. Return the row directly above the match, or the last used row if no match exists
    If Not foundCell Is Nothing Then
        FindLastRow = foundCell.row - 1
    Else
        FindLastRow = lastUsedRow
    End If
End Function

