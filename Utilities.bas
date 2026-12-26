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

Public Sub SetAutoSave(ByVal enable As Boolean, ByRef savedState As Boolean)
    On Error Resume Next
    If Not enable Then
        savedState = ThisWorkbook.AutoSaveOn
        If savedState Then ThisWorkbook.AutoSaveOn = False
    Else
        If savedState Then ThisWorkbook.AutoSaveOn = True
    End If
    On Error GoTo 0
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
        If currCell.value <> "" Then
            textLengthCounter = Len(currCell.value)
                Do While textLengthCounter > 0 And currCell.Characters(textLengthCounter, 1).Font.Superscript = True
                    textLengthCounter = textLengthCounter - 1
                    writeValueFlag = True
                Loop
            If writeValueFlag Then
                currCell.value = Left(currCell.value, textLengthCounter)
                writeValueFlag = False
            End If
            
        End If
    Next

End Sub

'this function trims/removes spaces leading to or after text in cells
Sub TrimProcedureDescriptons(userRange As Range)

    Dim currCell                As Range
    
    For Each currCell In userRange
        currCell.value = Application.WorksheetFunction.Trim(Application.WorksheetFunction.Clean(currCell.value))
    Next

End Sub

Function FindLastRow(entireColumn As Range) As Integer
' returns the absolute last used row of that column.

    Dim ws As Worksheet
    Dim colIndex As Long
    
    Set ws = entireColumn.Worksheet
    
    ' 1. Get the numeric index of the column directly from the passed range
    colIndex = entireColumn.column
    
    ' 2. Find the absolute last used data row using the numeric column index
    FindLastRow = ws.Cells(ws.Rows.Count, colIndex).End(xlUp).row
    
End Function

Sub WakeUpSpecificButtons()
' this sub wakes up buttons on an active sheet by setting them initially to not visible followed by visible
' button names are provided in an array and the algorithm ingnores buttons that are not present on a sheet

    Dim originalScreenUpdating As Boolean
    Dim wsName As String
    Dim buttonNames As Variant
    Dim btnName As Variant
    
    wsName = LCase(ActiveSheet.name)
    
    Select Case True
        ' INV_Adimn
        Case wsName = LCase(invAdminName)
            buttonNames = Array(btnName_studyTeamView, btnName_procedureBasedEffort, _
                                btnName_btnNAFees, btnName_btnIntrBdgtFee)
    
        ' INV_Procedures
        Case wsName = LCase(invProceduresName)
            buttonNames = Array(btnName_studyTeamView, btnName_procedureBasedEffort, btnName_cptCodeCheck)
    
        ' Bundled Rates
        Case wsName = LCase(bundledRatesName)
            buttonNames = Array(btnName_cptCodeCheck, btnName_btnNARows)
    
        ' Arm_*
        Case wsName Like "*" & LCase(Left(armTemplateName, 4)) & "*"
            buttonNames = Array(btnName_studyTeamView, btnName_sponsorLabels, btnName_procedureBasedEffort, btnName_cptCodeCheck, _
                                btnName_bdgtAnalysisRec, btnName_scratchPad, btnName_totalEffort, _
                                btnName_btnCurrSheetCalcsOnly, btnName_btnMakeSheetDriver, btnName_btnMakeSheetDependent, _
                                btnName_btnUpdateCABillCmts, btnName_btnImportNewArm, btnName_btnUpdateCalendar)
        Case Else
            Exit Sub
            
    End Select

    ' 2. Temporarily allow screen updates so Excel can physically draw the shapes
    originalScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = True
    
    ' 3. Loop through the array and target each button directly by name
    On Error Resume Next ' Prevents macro crashes if a button is currently hidden or missing
    For Each btnName In buttonNames
        With ActiveSheet.Shapes(btnName)
            ' Flip visibility off and on instantly to force a canvas repaint
            .Visible = msoFalse
            .Visible = msoTrue
            ' Snap the shape to the very top layout layer
            .ZOrder msoBringToFront
        End With
    Next btnName
    On Error GoTo 0
    
    ' 4. Restore the original screen updating state
    Application.ScreenUpdating = originalScreenUpdating

End Sub

' Helper routine that processes the button based entirely on your variables
Sub CheckAndRunButton(ws As Worksheet, shpName As String, setShpOn As Boolean, onShpCaption As String, offShpCaption As String)
    Dim shp As Shape
    Dim currentCaption As String
    Dim expectedCaption As String
    Dim macroName As String
    Dim i As Integer, runCount As Integer
    
    ' 1. Safely find the shape using your name variable
    On Error Resume Next
    Set shp = ws.Shapes(shpName)
    On Error GoTo 0
    
    ' 2. If the button name variable doesn't match a shape on the sheet, exit safely
    If shp Is Nothing Then Exit Sub
    
    ' 3. Check macro assignment; if nothing is assinged, exit the sub
    macroName = shp.OnAction
    If Len(macroName) = 0 Then Exit Sub
    
    ' 4. Determine what the caption SHOULD be based on your boolean state variable
    If setShpOn Then
        expectedCaption = onShpCaption
    Else
        expectedCaption = offShpCaption
    End If
    
    ' 5. Read the actual current text on the button shape
    currentCaption = Trim(shp.TextFrame2.TextRange.Text)
    
    ' 6. Run once if caption differs (case-insensitive), otherwise run twice
    If StrComp(currentCaption, expectedCaption, vbTextCompare) <> 0 Then
        runCount = 1
    Else
        runCount = 2
    End If
    
    On Error Resume Next
    For i = 1 To runCount
        Application.Run macroName, True
    Next i
    On Error GoTo 0

End Sub

Sub UnfreezeAndRemoveSplit()
    With ActiveWindow
        ' 1. Turn off frozen panes
        .FreezePanes = False
        
        ' 2. Remove any remaining horizontal or vertical split lines
        .Split = False
    End With
End Sub

