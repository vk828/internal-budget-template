Attribute VB_Name = "tool2_utilities"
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

Sub RemoveFootnotesFromSelectedRange(userRange As Range)
'this subroutine looks at each cell in a range and removes superscript

    Dim cRange As Range
    Dim counter As Integer
 
    'Remove Footnotes from provided range
    For Each cRange In userRange.Cells
            
        counter = Len(cRange.value)
        
        'if cell is empty, go to next cell
        If counter = 0 Then
            GoTo NextIteration
        
        'otherwise go from right to left and see if there are superscripts
        'this assumes that all possible superscripts are all on the right side of the string
        Else
            Do While counter > 0 And cRange.Characters(counter, 1).Font.Superscript = True
                counter = counter - 1
            Loop
                    
            cRange.value = Left(cRange.value, counter)
        End If
NextIteration:
    Next
End Sub

Function AreWorkbookAndWorksheetValid(ByVal workbookName As String, ByVal worksheetName As String)
'this function returns true workbook is open and worksheet exists within this workbook
'returns false otherwise and shows a message to the user to give feedback on what needs to be fixed

    If IsWorkbookOpen(workbookName) Then
        If IsSheetFound(Workbooks(workbookName), worksheetName) Then
            AreWorkbookAndWorksheetValid = True
        Else
            AreWorkbookAndWorksheetValid = False
            MsgBox "Can't find " & worksheetName & " within " & workbookName & " workbook. Please update the worksheet and try again."
        End If
    Else
        AreWorkbookAndWorksheetValid = False
        MsgBox workbookName & " workbook is NOT open. Please open it and try again."
    End If
End Function

Function IsWorkbookOpen(workbookName As String) As Boolean
'this function returns true if workbook is open, false otherwise

    Dim wkb As Workbook
    On Error Resume Next
    Set wkb = Workbooks(workbookName)
    On Error GoTo 0
    If wkb Is Nothing Then
        IsWorkbookOpen = False
    Else
        IsWorkbookOpen = True
    End If
End Function

Function IsSheetFound(ByVal wkb As Workbook, ByVal sheetName As String)
'this function returns true if a sheet with sheetName exists and false otherwise
'the function is case-insesitive

    Dim curSheet As Worksheet
    sheetName = LCase(sheetName)
    
    For Each curSheet In wkb.Worksheets
        If LCase(curSheet.name) = sheetName Then
            IsSheetFound = True
            Exit Function
        End If
    Next
    IsSheetFound = False
End Function

Function IsRangeStringValid(ws As Worksheet, rngString As String) As Boolean
'this function returns true if range string is valid and false otherwise

    Dim testRange As Range
    On Error GoTo InvalidRange
    Set testRange = ws.Range(rngString)
    On Error GoTo 0
    IsRangeStringValid = True
    Exit Function

InvalidRange:
    IsRangeStringValid = False
End Function

Function AssembleRangeComponentsToRange(columnIndex As Integer, _
                                        rowIndex_wkb As Integer, _
                                        rowIndex_wksh As Integer, _
                                        rowIndex_rng As Integer, _
                                        sourceSheet As Worksheet, _
                                        areWbAndShNamesFixed As Boolean) As Range
'this function returns a range built from range components listed on a sheet

    If areWbAndShNamesFixed Then
         With sourceSheet
            Set AssembleRangeComponentsToRange = sourceSheet.Range(CStr(.Cells(rowIndex_rng, columnIndex)))
        End With
    Else
        With sourceSheet
            Set AssembleRangeComponentsToRange = Workbooks(CStr(.Cells(rowIndex_wkb, columnIndex))). _
                                                    Worksheets(CStr(.Cells(rowIndex_wksh, columnIndex))). _
                                                    Range(CStr(.Cells(rowIndex_rng, columnIndex)))
        End With
    End If
End Function

Function SelectDataRngFromNoncontiguousHeaders(ByVal visitsRng As Range, ByVal proceduresRng As Range) As Range
'this function takes visit and procedure ranges and returns a data range
'it works for noncontiguous ranges

    Dim singleAreaRng As Range
    Dim allColumns As Range, allRows As Range
        
    'build union of all columns from headers
    For Each singleAreaRng In visitsRng.Areas
        If allColumns Is Nothing Then
            Set allColumns = singleAreaRng.entireColumn
        Else
            Set allColumns = Union(allColumns, singleAreaRng.entireColumn)
        End If
    Next singleAreaRng

    'build union of all rows from headers
    For Each singleAreaRng In proceduresRng.Areas
        If allRows Is Nothing Then
            Set allRows = singleAreaRng.EntireRow
        Else
            Set allRows = Union(allRows, singleAreaRng.EntireRow)
        End If
    Next singleAreaRng

    Set SelectDataRngFromNoncontiguousHeaders = Application.Intersect(allRows, allColumns)

End Function

Sub SwitchActiveSheet(rng As Range)

    'activates workbook
    rng.Worksheet.Parent.Activate
    
    'activates worksheet
    rng.Worksheet.Activate

End Sub

' this sub sets workbook's AutoSave feature
Sub SetWorkbookAutoSave(wb As Workbook, ByVal EnableAutoSave As Boolean)
    On Error Resume Next
    If Val(Application.Version) > 15 Then
        wb.AutoSaveOn = EnableAutoSave
    End If
End Sub

Function GetFirstRowAddress(ByVal rngString As String) As String
    Dim area As Range, resultRng As Range, targetRow As Range, isect As Range
    
    Set targetRow = Range(rngString).Areas(1).Rows(1).EntireRow
    
    For Each area In Range(rngString).Areas
        Set isect = Intersect(targetRow, area)
        If Not isect Is Nothing Then
            If resultRng Is Nothing Then
                Set resultRng = isect
            Else
                Set resultRng = Union(resultRng, isect)
            End If
        End If
    Next area
    
    GetFirstRowAddress = resultRng.Address(False, False)
End Function

Function GetFirstColAddress(ByVal rngString As String) As String
    Dim area As Range, resultRng As Range, targetCol As Range, isect As Range
    
    Set targetCol = Range(rngString).Areas(1).Columns(1).entireColumn
    
    For Each area In Range(rngString).Areas
        Set isect = Intersect(targetCol, area)
        If Not isect Is Nothing Then
            If resultRng Is Nothing Then
                Set resultRng = isect
            Else
                Set resultRng = Union(resultRng, isect)
            End If
        End If
    Next area
    
    GetFirstColAddress = resultRng.Address(False, False)
End Function

