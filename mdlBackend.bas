Attribute VB_Name = "mdlBackend"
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

Sub SetSheetVisibility()
    Dim shp As Shape
    Dim tbl As ListObject
    Dim row As ListRow
    Dim targetSheetName As String
    Dim visibilitySetting As String
    Dim wsTarget As Worksheet
    Dim currentText As String
    Dim isHiding As Boolean
    Dim btnShowCaption As String
    Dim btnHideCaption As String
    
    btnShowCaption = "Show All Sheets"
    btnHideCaption = "Hide Sheets"

    ' Turn off screen updating to eliminate flickering and boost speed
    Application.ScreenUpdating = False

    ' 1. Identify the specific shape that was clicked
    On Error Resume Next
    Set shp = ActiveSheet.Shapes(Application.Caller)
    On Error GoTo 0
    
    If shp Is Nothing Then
        MsgBox "This macro must be assigned to and run by clicking a Shape.", vbExclamation, "Macro Run Error"
        Application.ScreenUpdating = True
        Exit Sub
    End If

    currentText = LCase(Trim(shp.TextFrame2.TextRange.Text))

    ' 2. Determine action based on the current label of the shape
    If currentText = LCase(btnShowCaption) Then
        isHiding = False
    Else
        isHiding = True ' Defaults to hiding/applying table settings
    End If

    ' 3. Safely target the Excel Table named tblReleaseSpecs
    On Error Resume Next
    Set tbl = ActiveSheet.ListObjects("tblReleaseSpecs")
    On Error GoTo 0

    If tbl Is Nothing Then
        MsgBox "Error: Excel Table named 'tblReleaseSpecs' not found on this active sheet!", vbCritical, "Missing Table"
        Application.ScreenUpdating = True
        Exit Sub
    End If

    ' 4. Loop through table rows to dynamically change sheet visibility
    On Error Resume Next
    For Each row In tbl.ListRows
        targetSheetName = Trim(row.Range(1, 1).Value)          ' Column 1: Sheet Name
        visibilitySetting = LCase(Trim(row.Range(1, 2).Value)) ' Column 2: Specific State
        
        ' Keep the sheet housing the button and table visible so we don't lock ourselves out
        If targetSheetName <> "" Then
            Set wsTarget = ThisWorkbook.Sheets(targetSheetName)
            
            If Not wsTarget Is Nothing Then
                If isHiding Then
                    ' Hide dynamically based on what the table column dictates
                    Select Case visibilitySetting
                        Case "hidden"
                            wsTarget.Visible = xlSheetHidden
                        Case "very hidden"
                            wsTarget.Visible = xlSheetVeryHidden
                        Case Else
                            ' If the table row says "Visible" or is blank, leave it visible
                            wsTarget.Visible = xlSheetVisible
                            
                            ' turn off gridlines
                            wsTarget.Activate
                            ActiveWindow.DisplayGridlines = False
                    End Select
                Else
                    ' Force UNHIDE ALL back to a standard visible state
                    wsTarget.Visible = xlSheetVisible
                    
                    ' turn gridlines on
                    wsTarget.Activate
                    ActiveWindow.DisplayGridlines = True
                End If
            End If
            
            Set wsTarget = Nothing
        End If
    Next row
    On Error GoTo 0

    ' 5. Flip the text and fill color of the shape to prepare for the next click
    If isHiding Then
        shp.TextFrame2.TextRange.Text = btnShowCaption
        shp.Fill.ForeColor.RGB = RGB(46, 117, 182) ' Clean Blue
    Else
        shp.TextFrame2.TextRange.Text = btnHideCaption
        shp.Fill.ForeColor.RGB = RGB(198, 89, 17)  ' Clean Orange
    End If

    shp.Parent.Activate
    
    ' Restore native application parameters
    Application.ScreenUpdating = True
End Sub

Sub SetLabelsVisibility()
    Dim shp As Shape
    Dim tbl As ListObject
    Dim row As ListRow
    Dim targetSheetName As String
    Dim visibilitySetting As String
    Dim wsTarget As Worksheet
    Dim currentText As String
    Dim isHiding As Boolean
    Dim btnShowCaption As String
    Dim btnHideCaption As String
    
    btnShowCaption = "Show Labels"
    btnHideCaption = "Hide Labels"

    ' Turn off screen updating to eliminate flickering and boost speed
    Application.ScreenUpdating = False

    ' 1. Identify the specific shape that was clicked
    On Error Resume Next
    Set shp = ActiveSheet.Shapes(Application.Caller)
    On Error GoTo 0
    
    If shp Is Nothing Then
        MsgBox "This macro must be assigned to and run by clicking a Shape.", vbExclamation, "Macro Run Error"
        Application.ScreenUpdating = True
        Exit Sub
    End If

    currentText = LCase(Trim(shp.TextFrame2.TextRange.Text))

    ' 2. Determine action based on the current label of the shape
    If currentText = LCase(btnShowCaption) Then
        isHiding = False
    Else
        isHiding = True ' Defaults to hiding/applying table settings
    End If

    ' 3. Safely target the Excel Table named tblReleaseSpecs
    On Error Resume Next
    Set tbl = ActiveSheet.ListObjects("tblReleaseSpecs")
    On Error GoTo 0

    If tbl Is Nothing Then
        MsgBox "Error: Excel Table named 'tblReleaseSpecs' not found on this active sheet!", vbCritical, "Missing Table"
        Application.ScreenUpdating = True
        Exit Sub
    End If

    ' 4. Loop through table rows to dynamically change sheet visibility
    On Error Resume Next
    For Each row In tbl.ListRows
        targetSheetName = Trim(row.Range(1, 1).Value)          ' Column 1: Sheet Name
        visibilitySetting = LCase(Trim(row.Range(1, 3).Value)) ' Column 2: Specific State
        
        ' Keep the sheet housing the button and table visible so we don't lock ourselves out
        If targetSheetName <> "" Then
            Set wsTarget = ThisWorkbook.Sheets(targetSheetName)
            
            If Not wsTarget Is Nothing Then
                If isHiding Then
                    ' Hide dynamically based on what the table column dictates
                    If visibilitySetting = "yes" Then
                    
                        With wsTarget
                            .Rows(1).Hidden = True
                            .Columns(1).Hidden = True
                        End With
                    End If
                Else
                    ' Hide dynamically based on what the table column dictates
                    If visibilitySetting = "yes" Then
                    
                        With wsTarget
                            .Rows(1).Hidden = False
                            .Columns(1).Hidden = False
                        End With
                    End If
                End If
            End If
            
            Set wsTarget = Nothing
        End If
    Next row
    On Error GoTo 0

    ' 5. Flip the text and fill color of the shape to prepare for the next click
    If isHiding Then
        shp.TextFrame2.TextRange.Text = btnShowCaption
        shp.Fill.ForeColor.RGB = RGB(46, 117, 182) ' Clean Blue
    Else
        shp.TextFrame2.TextRange.Text = btnHideCaption
        shp.Fill.ForeColor.RGB = RGB(198, 89, 17)  ' Clean Orange
    End If

    shp.Parent.Activate
    
    ' Restore native application parameters
    Application.ScreenUpdating = True

End Sub

Sub ListWorksheetNames()
    Dim ws As Worksheet
    Dim listSheet As Worksheet
    Dim rowNum As Long
   
    ' Prevent screen flickering and speed up execution
    Application.ScreenUpdating = False
   
    ' Check if a sheet named "Sheet List" already exists
    On Error Resume Next
    Set listSheet = ActiveWorkbook.Worksheets("Sheet List")
    On Error GoTo 0
   
    ' If it doesn't exist, create it; if it does, clear it
    If listSheet Is Nothing Then
        Set listSheet = ActiveWorkbook.Worksheets.Add(Before:=ActiveWorkbook.Worksheets(1))
        listSheet.Name = "Sheet List"
    Else
        listSheet.Cells.Clear
    End If
   
    ' Add a header row
    listSheet.Cells(1, 1).Value = "Worksheet Names"
    listSheet.Cells(1, 1).Font.Bold = True
   
    ' Loop through all sheets and print their names
    rowNum = 2
    For Each ws In ActiveWorkbook.Worksheets
        ' Skip the list sheet itself
        If ws.Name <> "Sheet List" Then
            listSheet.Cells(rowNum, 1).Value = ws.Name
            rowNum = rowNum + 1
        End If
    Next ws
   
    ' Auto-fit the column width
    listSheet.Columns(1).AutoFit
   
    Application.ScreenUpdating = True
    MsgBox "Successfully listed " & (rowNum - 2) & " worksheet(s)!", vbInformation, "Done"
End Sub

Public Sub DisableEvents()
'Procedure_LookUp_Tool button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
  
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(Application.Caller)

    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnOffMsg_btnEvents Then
            btn.TextFrame2.TextRange.Text = btnOnMsg_btnEvents
            Application.EnableEvents = False
            
            ' Dynamic popup alert for the user
            MsgBox "Excel background events have been DISABLED." & vbCrLf & vbCrLf & _
               "Sheet automation will pause until you turn them back on.", _
               vbInformation, "Automation Paused"

        Else
            btn.TextFrame2.TextRange.Text = btnOffMsg_btnEvents
            Application.EnableEvents = True
            ' Dynamic popup alert for the user
            MsgBox "Excel background events have been ENABLED." & vbCrLf & vbCrLf & _
               "Sheet formulas and automation will now run normally.", _
               vbInformation, "Automation Active"
        End If
    End With

End Sub

Sub SetDefaultWorkbookButtonStates()

    Dim sh As Worksheet
    Set sh = ActiveSheet
    
    ' Turn off screen updating to prevent flickering
    Application.ScreenUpdating = False
    
    ' --- INV_Admin BUTTONS ---
    ThisWorkbook.Worksheets(invAdminName).Activate
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invAdminName), btnName_studyTeamView, True, btnShowMsg_studyTeamView, btnHideMsg_studyTeamView)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invAdminName), btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invAdminName), btnName_btnNAFees, False, btnShowMsg_btnNAFees, btnHideMsg_btnNAFees)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invAdminName), btnName_btnIntrBdgtFee, False, btnShowMsg_btnIntrBdgtFee, btnHideMsg_btnIntrBdgtFee)
    
    ' --- INV_Procedures BUTTONS ---
    ThisWorkbook.Worksheets(invProceduresName).Activate
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invProceduresName), btnName_studyTeamView, True, btnShowMsg_studyTeamView, btnHideMsg_studyTeamView)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invProceduresName), btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(invProceduresName), btnName_cptCodeCheck, False, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
    
    ' --- Arm_Template BUTTONS ---
    ThisWorkbook.Worksheets(armTemplateName).Activate
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_studyTeamView, True, btnShowMsg_studyTeamView, btnHideMsg_studyTeamView)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_sponsorLabels, False, btnShowMsg_sponsorLabels, btnHideMsg_sponsorLabels)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_cptCodeCheck, False, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_bdgtAnalysisRec, False, btnShowMsg_bdgtAnalysisRec, btnHideMsg_bdgtAnalysisRec)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_totalEffort, True, btnShowMsg_totalEffort, btnHideMsg_totalEffort)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(armTemplateName), btnName_scratchPad, True, btnShowMsg_scratchPad, btnHideMsg_scratchPad)
    
    ' --- Bundled Rates BUTTONS ---
    ThisWorkbook.Worksheets(bundledRatesName).Activate
    Call CheckAndRunButton(ThisWorkbook.Worksheets(bundledRatesName), btnName_btnNARows, False, btnShowMsg_btnNARows, btnHideMsg_btnNARows)
    Call CheckAndRunButton(ThisWorkbook.Worksheets(bundledRatesName), btnName_cptCodeCheck, False, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
    
    sh.Activate
    
    Application.ScreenUpdating = True
End Sub

' Helper routine that processes the button based entirely on your variables
Sub CheckAndRunButton(ws As Worksheet, shName As String, targetIsOn As Boolean, onCap As String, offCap As String)
    Dim shp As Shape
    Dim currentCaption As String
    Dim expectedCaption As String
    Dim macroName As String
    
    ' Safely find the shape using your name variable
    On Error Resume Next
    Set shp = ws.Shapes(shName)
    On Error GoTo 0
    
    ' If the button name variable doesn't match a shape on the sheet, exit safely
    If shp Is Nothing Then Exit Sub
    
    ' 1. Determine what the caption SHOULD be based on your boolean state variable
    If targetIsOn Then
        expectedCaption = onCap
    Else
        expectedCaption = offCap
    End If
    
    ' 2. Read the actual current text on the button shape
    currentCaption = Trim(shp.TextFrame.Characters.Text)
    
    ' 3. If the button text does not match the expected state variable, run its macro
    If currentCaption <> expectedCaption Then
        macroName = shp.OnAction
        
        If macroName <> "" Then
            On Error Resume Next
            Application.Run macroName
            On Error GoTo 0
        End If
    End If
End Sub
