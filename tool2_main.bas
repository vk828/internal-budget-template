Attribute VB_Name = "tool2_main"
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

'*****CONSTANTS*****
'input ranges
'row/column locations on a sheet where input ranges are stored
'data range is recalculated based on ranges provided for visit names and procedures
'the other ranges can be put in manually or selected with an input box during program execution
Dim column_ib As Integer

Dim row_workbookName As Integer
Dim row_sheetName As Integer
Dim row_proceduresRange As Integer
Dim row_visitNamesRange As Integer

' ib_visitsArray has five rows:
' row1 - segment name
' row2 - visit name
' row3 - visit-segment combination
' row4 - an absolute COLUMN number on a sheet where a visit is located
' row5 - an absolute COLUMN number on oncore billing grid where a corresponding visit is located;
'       0 means there is no corresponding visit in OnCore
'       -1 means that visit-segment combination = "" which means that a ROW is not a visit
Dim ib_visitsArray() As Variant

' ib_proceduresArray has five rows:
' row1 - not used
' row2 - not used
' row3 - procedure name
' row4 - an absolute ROW number on a sheet where a procedure is located
' row5 - an absolute ROW number on oncore billing grid where a corresponding procedure is located;
'       0 means there is no corresponding procedure in OnCore
'       -1 means that procedure = "" which means that a ROW is not a procedure
Dim ib_proceduresArray() As Variant

' oncore_visitsArray has five rows:
' row1 - segment name
' row2 - visit name
' row3 - visit-segment combination
' row4 - an absolute COLUMN number on a sheet where a visit is located
' row5 - 1 means a visit has a match on the internal budget; 0 means the visit doesn't have a match
Dim oncore_visitsArray() As Variant

' oncore_proceduresArray has five rows:
' row1 - not used
' row2 - not used
' row3 - procedure name
' row4 - an absolute ROW number on a sheet where a visit is located
' row5 - 1 means a procedure has a match on the internal budget; 0 means the procedure doesn't have a match
Dim oncore_proceduresArray() As Variant

'sheet where the tool is located
Dim toolSheet As Worksheet

Dim isAborted As Boolean

Sub InitializeInputs(areWbAndShNamesFixed)

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    column_ib = grid.column_tool2Ranges
    
    If areWbAndShNamesFixed Then
    
        row_workbookName = 0
        row_sheetName = 0
        
        If column_ib > 0 And _
           grid.row_armName > 0 And _
           grid.row_oncoreSegments > 0 Then
            
            row_proceduresRange = grid.row_armName
            row_visitNamesRange = grid.row_oncoreSegments
            
        ' in case label(s) are missing, store ranges in column 500 rows 2 and 3
        Else
            column_ib = 500
            row_proceduresRange = 2
            row_visitNamesRange = 3
        End If
    Else
        If column_ib > 0 And _
           grid.row_oncoreSegments = grid.row_armName + 1 And _
           grid.row_armName >= 4 Then
            
            row_workbookName = grid.row_armName - 2
            row_sheetName = grid.row_armName - 1
            row_proceduresRange = grid.row_armName
            row_visitNamesRange = grid.row_oncoreSegments
        Else
            column_ib = 500
            row_workbookName = 2
            row_sheetName = 3
            row_proceduresRange = 4
            row_visitNamesRange = 5
        End If
    End If

End Sub

Sub tool2_UpdateIntBdgtGridToOncore(areWbAndShNamesFixed As Boolean)
' Tool2 aka Update Calendar main subroutine
' areWbAndShNamesFixed sets whether the tool allows selecting workbook and worksheet
' for a tool called from the internal budget, areWbAndShNamesFixed should be set to TRUE
' for a standalone tool, areWbAndShNamesFixed should be set to FALSE
    
    'Int Bdgt ranges
    Dim ib_visitsRng As Range, ib_proceduresRng As Range, ib_gridRng As Range
    
    'OnCore ranges
    Dim rngCollection As New Collection         'collection of oncore ranges that
    Dim oncore_visitsRng As Range, oncore_proceduresRng As Range, oncore_gridRng As Range
      
    ' the assumption is that a user calls the program by clicking a button
    ' located on a sheet where default workbook (optional), worksheet (optional), and ranges are stored
    
    Set toolSheet = ActiveSheet
    isAborted = False
    
    ' ### STEP 1 ###
    ' call to find where on a sheet ranges are stored
    InitializeInputs areWbAndShNamesFixed
    
    ' ### STEP 2 ###
    ' get INTERNAL BUDGET RANGES
    ' exit sub if not successful
    Call tool2_selectIntBdgtComponents.SelectIntBdgtComponents(toolSheet, _
                                                                column_ib, _
                                                                row_workbookName, _
                                                                row_sheetName, _
                                                                row_proceduresRange, _
                                                                row_visitNamesRange, _
                                                                areWbAndShNamesFixed)
    
    ' if user clicks EXIT button or 'x', program stops executing
    If isAborted Then Exit Sub
                                                                
    ' set Int Bdgt ranges
    Call AssembleIntBdgtRanges(ib_visitsRng, _
                            ib_proceduresRng, _
                            ib_gridRng, _
                            toolSheet, _
                            areWbAndShNamesFixed)
    
    ' switch view to internal budget
    ib_proceduresRng.Worksheet.Parent.Activate
    ib_proceduresRng.Worksheet.Activate

    ' turn off internal budget autosave
    Call tool2_utilities.SetWorkbookAutoSave(ib_proceduresRng.Worksheet.Parent, False)
    
    SetupIntBdgtArrays ib_visitsRng, ib_proceduresRng

    '### STEP 3 ###
    'convert billing grid to internal budget grid type and get ONCORE RANGES
    'exit sub if not successful
    Set rngCollection = tool2_oncore.GetOncoreRanges(ib_proceduresRng.Worksheet.name)
    
    If rngCollection.Count = 0 Then Exit Sub
    
    Set oncore_proceduresRng = rngCollection(1)
    Set oncore_visitsRng = rngCollection(2)
    Set oncore_gridRng = rngCollection(3)
    
    SetupOncoreArrays oncore_visitsRng, oncore_proceduresRng
    
    '### STEP 4 ###
    'update visit and procedure names on the internal budget
    'exit sub if user terminates the program by clicking 'Exit'
    If tool2_overwriteNamesAndReport.OverwriteProcedureAndVisitNames(ib_proceduresArray, _
                                                            ib_visitsArray, _
                                                            oncore_proceduresArray, _
                                                            oncore_visitsArray, _
                                                            ib_proceduresRng, _
                                                            ib_visitsRng, _
                                                            oncore_proceduresRng, _
                                                            oncore_visitsRng) Then Exit Sub
    '### STEP 5 ###
    'process internal budget grid
    Call ProcessGrids(ib_visitsArray, _
                        ib_visitsRng, _
                        ib_proceduresRng, _
                        ib_gridRng, _
                        oncore_visitsRng, _
                        oncore_proceduresRng, _
                        oncore_gridRng)

End Sub

Sub SetupIntBdgtArrays(ib_visitsRng As Range, ib_proceduresRng As Range)
' Internal Budget ARRAYS setup
' set up internal budget Visits and Procedures arrays***
    
    Dim totalvisits As Integer
    Dim totalProcedures As Integer
    Dim visitName As String
    Dim segmentName As String
    Dim combinedSegmentVisitName As String
    Dim procedureName As String
    Dim i As Integer
    Dim j As Integer
    Dim currCell As Range
    
    ' number of visits selected
    totalvisits = ib_visitsRng.Cells.Count
    
    ' resize array
    ReDim ib_visitsArray(1 To 5, 1 To totalvisits)
        
    ' populate Internal Budget Visits array
    For Each currCell In ib_visitsRng
    
        If IsError(currCell.Offset(-1, 0).value) Then
            segmentName = "*Error Found - clear or fix the cell*"
        Else
            segmentName = currCell.Offset(-1, 0).value
        End If
        
        If IsError(currCell.value) Then
            visitName = "*Error Found - clear or fix the cell*"
        Else
            visitName = currCell.value
        End If
        
        If (segmentName = "" And visitName = "") Then
            combinedSegmentVisitName = ""
        ElseIf segmentName = "" Then
            combinedSegmentVisitName = visitName
        Else
            combinedSegmentVisitName = visitName & " " & Split(segmentName, Chr(10))(0)
        End If

        j = j + 1
        ib_visitsArray(1, j) = segmentName
        ib_visitsArray(2, j) = visitName
        ib_visitsArray(3, j) = combinedSegmentVisitName
        ib_visitsArray(4, j) = currCell.column
        ib_visitsArray(5, j) = 0
        
    Next currCell

    ' number of procedures selected
    totalProcedures = ib_proceduresRng.Cells.Count
    
    ' resize array
    ReDim ib_proceduresArray(1 To 5, 1 To totalProcedures)
    
    ' populate Internal Budget Procedures array
    j = 0 'reset counter
    For Each currCell In ib_proceduresRng
    
    
        If IsError(currCell.value) Then
            procedureName = "*Error Found - clear or fix the cell*"
        Else
            procedureName = currCell.value
        End If
        
        j = j + 1
        ib_proceduresArray(3, j) = procedureName
        ib_proceduresArray(4, j) = currCell.row
        ib_proceduresArray(5, j) = 0
        
    Next currCell

End Sub

Sub SetupOncoreArrays(oncore_visitsRng As Range, oncore_proceduresRng As Range)
' OnCore ARRAYS setup
' set up OnCore Visits and Procedures arrays
    
    Dim totalvisits As Integer
    Dim totalProcedures As Integer
    Dim visitName As String
    Dim segmentName As String
    Dim combinedSegmentVisitName As String
    Dim procedureName As String
    Dim i As Integer
    Dim j As Integer
    Dim currCell As Range
    
    ' number of visits
    totalvisits = oncore_visitsRng.Cells.Count
    
    ' resize array
    ReDim oncore_visitsArray(1 To 5, 1 To totalvisits)
    
    ' populate OnCore Visits array
    j = 0 'reset counter
    For Each currCell In oncore_visitsRng
    
        j = j + 1
        
        If IsError(currCell.Offset(-1, 0).value) Then
            segmentName = "*Error Found - clear or fix the cell*"
        Else
            segmentName = currCell.Offset(-1, 0).value
        End If
        
        If IsError(currCell.value) Then
            visitName = "*Error Found - clear or fix the cell*"
        Else
            visitName = currCell.value
        End If
        
        ' fill missing segment names
        If visitName <> "" And segmentName = "" Then
            segmentName = oncore_visitsArray(1, j - 1)
        End If
        
        If (segmentName = "" And visitName = "") Then
            combinedSegmentVisitName = ""
        ElseIf segmentName = "" Then
            combinedSegmentVisitName = visitName
        Else
            combinedSegmentVisitName = visitName & " " & Split(segmentName, Chr(10))(0)
        End If

        oncore_visitsArray(1, j) = segmentName
        oncore_visitsArray(2, j) = visitName
        oncore_visitsArray(3, j) = combinedSegmentVisitName
        oncore_visitsArray(4, j) = currCell.column
        oncore_visitsArray(5, j) = 0
        
    Next currCell

    ' number of procedures
    totalProcedures = oncore_proceduresRng.Cells.Count
    
    ' resize array
    ReDim oncore_proceduresArray(1 To 5, 1 To totalProcedures)
    
    ' populate OnCore Procedures array
    j = 0 'reset counter
    For Each currCell In oncore_proceduresRng
    
        If IsError(currCell.value) Then
            procedureName = "*Error Found - clear or fix the cell*"
        Else
            procedureName = currCell.value
        End If
        
        j = j + 1
        oncore_proceduresArray(3, j) = procedureName
        oncore_proceduresArray(4, j) = currCell.row
        oncore_proceduresArray(5, j) = 0
        
    Next currCell

End Sub

Private Sub ProcessGrids(ib_visitsArray() As Variant, _
                            ib_visitsRng As Range, _
                            ib_proceduresRng As Range, _
                            ib_gridRng As Range, _
                            oncore_visitsRng As Range, _
                            oncore_proceduresRng As Range, _
                            oncore_gridRng As Range)
'subroutine to process grids; takes three ranges from Int Bdgt and three from OnCore

    Dim dateStampStr As String
    Dim msg As String
    dateStampStr = "[" & Format(Date, "ddmmmyy") & " tool2 execution] "
    
    Dim ib_rows As Integer, ib_currRow As Integer, ib_columns As Integer, ib_currColumn As Integer
    Dim oncore_rows As Integer, oncore_columns As Integer
    Dim oncore_currRow As Variant, oncore_currColumn As Variant 'Variant type because Variant can hold CVErr that might be returned by Application.Match
    
    Dim ib_value As Variant
    Dim oncore_value As Variant

    Dim procedureName As String
    Dim visitName As String
    
    Dim Response As Integer
    
    Dim fillColor_sameEmpty As Long             'cell was empty before and is empty now (curr oncore = prev int bdgt)
    Dim fillColor_sameValue As Long             'cell before and now has the same value (curr oncore = prev int bdgt)
    Dim fillColor_updatedToOncore As Long       'cell updated to OnCore value (prev int bdgt <> oncore; updated to oncore)
    Dim fillColor_differentFromOncore As Long   'prev int bdgt value is kept; oncore is different. OR procedure/visit are not in oncore

    Dim visitNotFoundArray() As Boolean            'declare dynamic array (no size yet)

    fillColor_sameEmpty = RGB(217, 217, 217)            'grey
    fillColor_sameValue = xlNone                        'none
    fillColor_updatedToOncore = RGB(255, 255, 0)        'yellow
    fillColor_differentFromOncore = RGB(187, 225, 250)  'misty blue

    'ib_rows = ib_proceduresRng.rows.count
    'ib_columns = ib_visitsRng.Columns.count
    
    ReDim visitNotFoundArray(1 To ib_visitsRng.Count)      'set a size of the array; all elements are initialized to False
    
    Dim hCell As Range
    Dim i As Integer
    
    'loop through procedures on internal budget
    'For ib_currRow = 1 To ib_rows
    For Each hCell In ib_proceduresRng
        
        ib_currRow = hCell.row
        
        'procedure name from internal budget
        procedureName = Application.WorksheetFunction.Trim(Application.WorksheetFunction.Clean(hCell.value))
        
        'find row where the internal budget procedure is located on oncore document
        'if not found, Application.Match returns CVErr
        oncore_currRow = Application.Match(procedureName, oncore_proceduresRng, 0)
        
        'if procedure is not found
        If IsError(oncore_currRow) Then
            Call tool2_cases.ProcedureNotFound(hCell, _
                    Application.Intersect(ib_gridRng, ib_proceduresRng.Worksheet.Rows(ib_currRow)), _
                    fillColor_differentFromOncore)
            GoTo nextProcedure
        End If
        
        'make oncore_currRow an absolute row not a relative to procedure range
        oncore_currRow = oncore_currRow + 4
        
        'loop through visits on internal budget
        For i = 1 To UBound(ib_visitsArray, 2)
            
            ib_currColumn = ib_visitsArray(4, i)
                        
            'find column where the internal budget visit is located on oncore document
            'if not found, Application.Match returns CVErr
            oncore_currColumn = ib_visitsArray(5, i)
            
            'if visit is not found
            If oncore_currColumn < 1 Then
                
                'process this one time per visit ONLY
                If visitNotFoundArray(i) = False Then
                    Call tool2_cases.VisitNotFound(ib_visitsRng.Cells(i), _
                            Application.Intersect(ib_gridRng, ib_proceduresRng.Worksheet.Columns(ib_currColumn)), _
                            fillColor_differentFromOncore)
                    visitNotFoundArray(i) = True
                End If
                
                GoTo nextVisit
            End If
            
            ib_value = ib_proceduresRng.Worksheet.Cells(ib_currRow, ib_currColumn).value
            oncore_value = oncore_gridRng.Worksheet.Cells(oncore_currRow, oncore_currColumn).value

            'case1 - ib = "" and oncore = ""
            If ib_value = "" And oncore_value = "" Then

                Call tool2_cases.PrevAndCurrEqualNothing(ib_proceduresRng.Worksheet.Cells(ib_currRow, ib_currColumn), fillColor_sameEmpty)

            'case2 - ib = oncore
            ElseIf ib_value = oncore_value Then

                Call tool2_cases.PrevAndCurrEqualX(ib_proceduresRng.Worksheet.Cells(ib_currRow, ib_currColumn), fillColor_sameValue)

            'case3 - ib = "" and oncore <> ""
            ElseIf ib_value = "" And oncore_value <> "" Then

                Call tool2_cases.PrevNothingCurrX(ib_proceduresRng.Worksheet.Cells(ib_currRow, ib_currColumn), fillColor_updatedToOncore, ib_value, oncore_value)

            'case4 - ib = "inv/invc" or "effort" or "hhn/hh" and oncore = 1
            'case5 - ib = "hhn/hh" and oncore_value <> ""
            ElseIf isPrevEffortCurrOne(ib_value, oncore_value) Or _
                    isPrevInvoiceCurrOne(ib_value, oncore_value) Or _
                    isPrevHHNCurrX(ib_value, oncore_value) Then

                Call tool2_cases.PrevEquivalentToOneCurrOne(ib_proceduresRng.Worksheet.Cells(ib_currRow, ib_currColumn), fillColor_sameValue, ib_value, oncore_value)

            'case6 - ib <> oncore
            Else
            
                If tool2_cases.PrevXCurrY(ib_proceduresRng.Worksheet.Cells(ib_currRow, ib_currColumn), _
                                            oncore_gridRng.Worksheet.Cells(oncore_currRow, oncore_currColumn), _
                                            visitName, _
                                            procedureName, _
                                            fillColor_updatedToOncore, _
                                            fillColor_differentFromOncore, _
                                            ib_value, _
                                            oncore_value) = 1 Then
                    oncore_gridRng.Worksheet.Parent.Close SaveChanges:=False 'close workbook
                    Exit Sub
                End If
            
            End If
nextVisit:
        Next i
    
nextProcedure:
    Next hCell
        
Call Done(oncore_gridRng)

End Sub


Private Sub Done(rng As Range)
'shows message that the program is done
    
    rng.Worksheet.Parent.Close SaveChanges:=False 'close workbook
    MsgBox ("Update Calendar tool finished updating the grid.")

End Sub

Private Function AssembleIntBdgtRanges(ByRef ib_visits_rng As Range, _
                                    ByRef ib_procedures_rng As Range, _
                                    ByRef ib_grid_rng As Range, _
                                    toolSheet As Worksheet, _
                                    areWbAndShNamesFixed As Boolean)

    Set ib_visits_rng = tool2_utilities.AssembleRangeComponentsToRange(column_ib, row_workbookName, row_sheetName, row_visitNamesRange, toolSheet, areWbAndShNamesFixed)
    Set ib_procedures_rng = tool2_utilities.AssembleRangeComponentsToRange(column_ib, row_workbookName, row_sheetName, row_proceduresRange, toolSheet, areWbAndShNamesFixed)
    
    Set ib_grid_rng = tool2_utilities.SelectDataRngFromNoncontiguousHeaders(ib_visits_rng, ib_procedures_rng)

End Function
 
Private Function isPrevInvoiceCurrOne(prev As Variant, curr As Variant) As Boolean

    If (StrComp(CStr(prev), "inv", vbTextCompare) = 0 Or StrComp(CStr(prev), "invc", vbTextCompare) = 0) _
        And IsNumeric(curr) Then
        If CInt(curr) = 1 Then
            isPrevInvoiceCurrOne = True
        Else
            isPrevInvoiceCurrOne = False
        End If
    Else
        isPrevInvoiceCurrOne = False
    End If

End Function

Private Function isPrevHHNCurrX(prev As Variant, curr As Variant) As Boolean

    If (StrComp(CStr(prev), "hhn", vbTextCompare) = 0 Or StrComp(CStr(prev), "hh", vbTextCompare) = 0) _
        And curr <> "" Then
        isPrevHHNCurrX = True
    Else
        isPrevHHNCurrX = False
    End If

End Function

Private Function isPrevEffortCurrOne(prev As Variant, curr As Variant) As Boolean

    If StrComp(CStr(prev), "effort", vbTextCompare) = 0 And IsNumeric(curr) Then
        If CInt(curr) = 1 Then
            isPrevEffortCurrOne = True
        Else
            isPrevEffortCurrOne = False
        End If
    Else
        isPrevEffortCurrOne = False
    End If

End Function

Sub WriteComponentsToExcel(wbName As String, _
                            shName As String, _
                            proceduresAddr As String, _
                            visitsAddr As String, _
                            areWbAndShNamesDisabled As Boolean)
' this sub writes ranges to excel
' if workbook and worksheet comboboxes are disabled, write only two ranges
' otherwise, write all four
    
    If areWbAndShNamesDisabled Then
        With toolSheet
            .Cells(row_proceduresRange, column_ib) = proceduresAddr
            .Cells(row_visitNamesRange, column_ib) = visitsAddr
        End With
    Else
        With toolSheet
            .Cells(row_workbookName, column_ib) = wbName
            .Cells(row_sheetName, column_ib) = shName
            .Cells(row_proceduresRange, column_ib) = proceduresAddr
            .Cells(row_visitNamesRange, column_ib) = visitsAddr
        End With
    End If

    tool2_utilities.SwitchActiveSheet (toolSheet.Cells(1, 1))
    
End Sub

Sub AbortSelectingRanges()
    tool2_utilities.SwitchActiveSheet (toolSheet.Cells(1, 1))
    isAborted = True
End Sub


