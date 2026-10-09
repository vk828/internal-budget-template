Attribute VB_Name = "mdlButtons"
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

Public Const btnName_studyTeamView As String = "btnStudyTeamView"
Public Const btnName_sponsorLabels As String = "btnSponsorLabels"
Public Const btnName_procedureBasedEffort As String = "btnProcedureBasedEffort"
Public Const btnName_cptCodeCheck As String = "btnCptCodeCheck"
Public Const btnName_bdgtAnalysisRec As String = "btnBdgtAnalysisRec"
'Public Const btnName_check As String = "btnCheck"
Public Const btnName_scratchPad As String = "btnScratchPad"
Public Const btnName_totalEffort As String = "btnTotalEffort"
Public Const btnName_btnNAFees As String = "btnNAFees"
Public Const btnName_btnIntrBdgtFee As String = "btnIntrBdgtFee"
Public Const btnName_btnNARows As String = "btnNARows"
Public Const btnName_btnRevCodeTable As String = "btnRevCodeTable"
Public Const btnName_btnCurrSheetCalcsOnly  As String = "btnCurrSheetCalcsOnly"
Public Const btnName_btnEvents  As String = "btnEvents"

Public Const btnShowMsg_studyTeamView As String = "Show Study Team View"
Public Const btnShowMsg_sponsorLabels As String = "Show Sponsor Labels"
Public Const btnShowMsg_procedureBasedEffort As String = "Show Effort Based Costs"
Public Const btnShowMsg_cptCodeCheck As String = "Show CPT Code Check"
Public Const btnShowMsg_bdgtAnalysisRec As String = "Show Budget Analysis and Recon"
'Public Const btnShowMsg_check As String = "Show Visit Reconciliation Tool"
Public Const btnShowMsg_scratchPad As String = "Show Scratch Pad"
Public Const btnShowMsg_totalEffort As String = "Show Total Effort"
Public Const btnShowMsg_btnNAFees As String = "Show All Fees"
Public Const btnShowMsg_btnIntrBdgtFee As String = "Show Internal Admin Items"
Public Const btnShowMsg_btnNARows As String = "Show N/A Rows"
Public Const btnShowMsg_btnRevCodeTable As String = "Show Rev Code Table"

' can't add "& Chr(10) &" to a constant; this is a workaround
Public btnHideMsg_studyTeamView As String

Public Const btnHideMsg_sponsorLabels As String = "Hide Sponsor Labels"
Public Const btnHideMsg_procedureBasedEffort As String = "Hide Effort Based Costs"
Public Const btnHideMsg_cptCodeCheck As String = "Hide CPT Code Check"
Public Const btnHideMsg_bdgtAnalysisRec As String = "Reset/Hide Budget Analysis and Recon"
'Public Const btnHideMsg_check As String = "Reset/Hide Visit Reconciliation Tool"
Public Const btnHideMsg_scratchPad As String = "Hide Scratch Pad"
Public Const btnHideMsg_totalEffort As String = "Hide Total Effort"
Public Const btnHideMsg_btnNAFees As String = "Hide N/A Fees"
Public Const btnHideMsg_btnIntrBdgtFee As String = "Hide Internal Admin Items"
Public Const btnHideMsg_btnNARows As String = "Hide N/A Rows"
Public Const btnHideMsg_btnRevCodeTable As String = "Hide Rev Code Table"

Public Const btnOnMsg_btnCurrSheetCalcsOnly = "Calculate Current Sheet Only"
Public Const btnOffMsg_btnCurrSheetCalcsOnly = "Calculate All Sheets"

Public Const btnOnMsg_btnEvents = "Enable Events"
Public Const btnOffMsg_btnEvents = "Disable Events"

Public Sub InitializeConstants()
    btnHideMsg_studyTeamView = "Unhide All" & vbLf & "(Reset View)"
End Sub

' 1. THE BUTTON MACRO: Freezes the rest of the workbook
Sub FreezeOthersAndCalculateOnlyActive()
    
    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
  
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(Application.Caller)

    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnOnMsg_btnCurrSheetCalcsOnly Then
            btn.TextFrame2.TextRange.Text = btnOffMsg_btnCurrSheetCalcsOnly
            
            ' Lock down the workbook into manual calculation mode
            Application.Calculation = xlCalculationManual
        
        '    ' Hide any cross-out / stale formatting lines
        '    Application.FormatStaleValues = False
        
            ' Force the initial calculation on your active sheet
            ActiveSheet.Calculate

            MsgBox "Calculating " & ActiveSheet.Name & " (current worksheet only). All other worksheets are paused.", vbInformation, "Excel Speed Boost - ON"
            
        Else
            btn.TextFrame2.TextRange.Text = btnOnMsg_btnCurrSheetCalcsOnly
            
            ' Enable auto calculation mode
            Application.Calculation = xlCalculationAutomatic
        
        '    ' Show any cross-out / stale formatting lines
        '    Application.FormatStaleValues = True

            MsgBox "Calculation mode restored. All worksheets updating in real time.", vbInformation, "Excel Speed Boost - OFF"
        End If
    End With
    
    
End Sub

Public Sub ShowRevCodeTable()
'Procedure_LookUp_Tool button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
  
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(Application.Caller)

    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnShowMsg_btnRevCodeTable Then
            btn.TextFrame2.TextRange.Text = btnHideMsg_btnRevCodeTable
            .Rows("8:26").Hidden = False
        Else
            btn.TextFrame2.TextRange.Text = btnShowMsg_btnRevCodeTable
            .Rows("8:26").Hidden = True
        End If
    End With


End Sub

Public Sub ShowCPTCodeCheck()
'arm_template button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If grid.column_chargemaster = 0 Then Exit Sub
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_cptCodeCheck)

    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnHideMsg_cptCodeCheck Then
            btn.TextFrame2.TextRange.Text = btnShowMsg_cptCodeCheck
            .Range(.Cells(1, 2), .Cells(1, grid.column_chargemaster + 2)).entireColumn.Hidden = True
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_cptCodeCheck
            .Range(.Cells(1, 2), .Cells(1, grid.column_chargemaster + 2)).entireColumn.Hidden = False
        End If
    End With

End Sub

Public Sub ShowProcedureEffort()
'arm_template button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With
    
    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_piEffort = 0 Or _
        grid.row_beginEffortSubtotals = 0 Or _
        grid.row_endEffortSubtotals = 0) Then Exit Sub
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_procedureBasedEffort)
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort Then
            btn.TextFrame2.TextRange.Text = btnShowMsg_procedureBasedEffort
            .Range(.Columns(grid.column_piEffort), .Columns(grid.column_piEffort + 2)).Hidden = True
            .Rows(grid.row_beginEffortSubtotals & ":" & grid.row_endEffortSubtotals + 1).Hidden = True
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort
            ShowTitleSpecificProcedureEffort
        End If
    End With
End Sub

Private Sub ShowTitleSpecificProcedureEffort()
'sub that is called by ShowProcedureEffort sub when the requirement is to show

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    Dim titleIsEnabled As Boolean
    
    Dim i As Integer
    
    With ActiveSheet
            
        For i = 0 To 2
        
            If mdlSalaryCalcs.IsTitleEnabled(ActiveSheet.Parent, i) Then
                'unhide colums that apply
                .Columns(grid.column_piEffort + i).Hidden = False
                .Rows(grid.row_beginEffortSubtotals + 1 + i).Hidden = False
                titleIsEnabled = True
            End If
        Next i
        
        If titleIsEnabled Then
            'unhide the header and space row if at least one title is enabled
            .Rows(grid.row_beginEffortSubtotals).Hidden = False
            .Rows(grid.row_endEffortSubtotals + 1).Hidden = False
        End If
            
    End With

End Sub

Public Sub ShowFeeEffort()
'INV_Admin button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With
    
    Dim grid As New clsGridInvAdmin
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_firstEffort = 0) Then Exit Sub
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_procedureBasedEffort)
    
    Dim i As Integer
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort Then
            btn.TextFrame2.TextRange.Text = btnShowMsg_procedureBasedEffort
            .Range(.Columns(grid.column_firstEffort), .Columns(grid.column_firstEffort + 8)).Hidden = True
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_procedureBasedEffort
            
            'hide all columns in case a user unhid any manually
            .Range(.Columns(grid.column_firstEffort), .Columns(grid.column_firstEffort + 8)).Hidden = True
            
            'unhide those that are enabled
            For i = 0 To 8
                If mdlSalaryCalcs.IsTitleEnabled(ActiveSheet.Parent, i) Then
                    'unhide colums that apply
                    .Columns(grid.column_firstEffort + i).Hidden = False
                End If
            Next i
        End If
    End With
End Sub

Public Sub ShowStudyTeamView()

'    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If
    
    InitializeConstants

    If ActiveSheet.Name = invAdminName Then
        ShowStudyTeamView_InvAdim
    Else
        ShowStudyTeamView_ArmsAndInvProcedures
    End If

End Sub

Private Sub ShowStudyTeamView_InvAdim()
'INV_Admin button
    
    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If
    
    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGridInvAdmin
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.row_start = 0 Or _
        grid.row_end = 0 Or _
        grid.column_intrBdgtFee = 0 Or _
        grid.column_firstEffort = 0 Or _
        grid.column_budgetRate = 0 Or _
        grid.column_feeTableComment = 0 Or _
        grid.column_sponsorFee = 0) Then Exit Sub

    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_studyTeamView)
    
    Dim i As Integer
    Dim currRow As Integer
    Dim feeName As String
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView Then
                        
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnHideMsg_studyTeamView
            
            ' 2. change captions for three other buttons
            UpdateShapeText ActiveSheet, btnName_procedureBasedEffort, btnShowMsg_procedureBasedEffort
            UpdateShapeText ActiveSheet, btnName_btnNAFees, btnShowMsg_btnNAFees
            UpdateShapeText ActiveSheet, btnName_btnIntrBdgtFee, btnShowMsg_btnIntrBdgtFee
            
            ' 3. Hide IntrBdgtFee
            .Columns(grid.column_intrBdgtFee).Hidden = True
            
            ' 4. Hide Effort columns
            .Range(.Columns(grid.column_firstEffort), .Columns(grid.column_firstEffort + 8)).Hidden = True
            
            ' 5. Hide columns after frequency
            
            .Range(.Columns(grid.column_budgetRate + 3), .Columns(grid.column_feeTableComment)).Hidden = True
            
            ' 6. Hide N/As
            'turn off screen updating and autocalculation
            Application.ScreenUpdating = False
            Application.Calculation = xlManual
            
            For i = 1 To grid.row_end - grid.row_start - 1
                currRow = grid.row_start + i
                
                ' Safeguard against cell errors (#REF!, #VALUE!, etc.) crashing the code
                If Not IsError(.Cells(currRow, grid.column_sponsorFee).Value) Then
                    feeName = CStr(.Cells(currRow, grid.column_sponsorFee).Value)
                
                    If LCase(feeName) = "n/a" Or LCase(feeName) = "na" Then
                        .Rows(currRow).Hidden = True
                        feeName = ""
                    End If
                End If
            Next i
            
            ' 7. Hide Totals row
            .Rows(grid.row_end + 1).Hidden = True
            
            'turn on screen updating and autocalculation
            Application.ScreenUpdating = True
            Application.Calculation = xlAutomatic
        Else
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView
            
            ' 2. change captions for three other buttons
            UpdateShapeText ActiveSheet, btnName_procedureBasedEffort, btnHideMsg_procedureBasedEffort
            UpdateShapeText ActiveSheet, btnName_btnNAFees, btnHideMsg_btnNAFees
            UpdateShapeText ActiveSheet, btnName_btnIntrBdgtFee, btnHideMsg_btnIntrBdgtFee
            
            ' 3. Unhide IntrBdgtFee
            .Columns(grid.column_intrBdgtFee).Hidden = False
            
            ' 4. Unhide Effort columns
            'hide all columns in case a user unhid any manually
            .Range(.Columns(grid.column_firstEffort), .Columns(grid.column_firstEffort + 8)).Hidden = True
            
            'unhide those that are enabled
            For i = 0 To 8
                If mdlSalaryCalcs.IsTitleEnabled(ActiveSheet.Parent, i) Then
                    'unhide colums that apply
                    .Columns(grid.column_firstEffort + i).Hidden = False
                End If
            Next i

            ' 5. Unhide columns after frequency
            
            .Range(.Columns(grid.column_budgetRate + 3), .Columns(grid.column_feeTableComment)).Hidden = False

            ' 6. Unhide all fees
            .Rows(grid.row_start & ":" & grid.row_end).Hidden = False
            
            ' 7. Hide Totals row
            .Rows(grid.row_end + 1).Hidden = False

        End If
    End With

End Sub

Private Sub ShowStudyTeamView_ArmsAndInvProcedures()
'Arm_Template button
'INV_Procedures button
    
    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    ' applies to both
    If (grid.column_chargemaster = 0 Or _
        grid.column_cptCode = 0 Or _
        grid.column_budgetRate = 0 Or _
        grid.column_advancedButtons = 0 Or _
        grid.row_beginEffortSubtotals = 0 Or _
        grid.row_endEffortSubtotals = 0 Or _
        grid.column_piEffort = 0) Then Exit Sub
    
    'applies to INV_procedures specifically
    If ActiveSheet.Name = invProceduresName Then
        If (grid.column_onCoreProcedures = 0) Then Exit Sub
    
    'applies to Arms specifically
    Else
        If (grid.column_sponsorProcedures = 0 Or _
            grid.row_sponsorVisits = 0 Or _
            grid.row_sponsorTotals = 0 Or _
            grid.row_lastTotalEffort = 0 Or _
            grid.row_scratchPadTop = 0 Or _
            grid.row_scratchPadBottomPlus1 = 0 Or _
            grid.row_firstTotalEffort = 0) Then Exit Sub
    End If
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_studyTeamView)
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView Then
                        
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnHideMsg_studyTeamView
            
            ' 2. change captions for three other buttons if on 'Arm*'
            If .Name <> invProceduresName Then
                UpdateShapeText ActiveSheet, btnName_sponsorLabels, btnShowMsg_sponsorLabels
                UpdateShapeText ActiveSheet, btnName_procedureBasedEffort, btnShowMsg_procedureBasedEffort
                UpdateShapeText ActiveSheet, btnName_cptCodeCheck, btnShowMsg_cptCodeCheck
                UpdateShapeText ActiveSheet, btnName_bdgtAnalysisRec, btnShowMsg_bdgtAnalysisRec
                'UpdateShapeText ActiveSheet, btnName_check, btnShowMsg_check
                UpdateShapeText ActiveSheet, btnName_scratchPad, btnShowMsg_scratchPad
                UpdateShapeText ActiveSheet, btnName_totalEffort, btnShowMsg_totalEffort
            Else
                UpdateShapeText ActiveSheet, btnName_procedureBasedEffort, btnShowMsg_procedureBasedEffort
                UpdateShapeText ActiveSheet, btnName_cptCodeCheck, btnShowMsg_cptCodeCheck
            End If
            
            ' 3. Hide COLUMNs: from second through Chargemaster + 2
            .Range(.Columns(2), .Columns(grid.column_chargemaster + 2)).Hidden = True
            
            ' 4. Hide COLUMN: Sponsor Procedures for 'Arm_...' sheets and Oncore Procedures for 'Invoices_Procedures' sheet
            If .Name <> invProceduresName Then
                .Columns(grid.column_sponsorProcedures).Hidden = True
            Else
                .Columns(grid.column_onCoreProcedures).Hidden = True
            End If
            
            ' 5. Hide COLUMNs: from CPT Code + 1 through Budget Rate - 1
            .Range(.Columns(grid.column_cptCode + 1), .Columns(grid.column_budgetRate - 1)).Hidden = True
            
            ' 6. Hide advanced buttons
            .Columns(grid.column_advancedButtons).Hidden = True
                    
            If .Name <> invProceduresName Then
                ' 7. Hide ROW: Sponsor Visits
                .Rows(grid.row_sponsorVisits).Hidden = True
    
                ' 8. Hide ROWs: from Sponsor Totals - 2 through Last Total Effort and from Scratch Pad Tob to Bottom
                .Rows(grid.row_sponsorTotals - 2 & ":" & grid.row_lastTotalEffort + 1).Hidden = True
                .Rows(grid.row_scratchPadTop & ":" & grid.row_scratchPadBottomPlus1 - 1).Hidden = True
            End If
            
            '9. Hide procedure effort rows
            .Rows(grid.row_beginEffortSubtotals & ":" & grid.row_endEffortSubtotals + 1).Hidden = True
            
        Else
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView
            
            ' 2. change captions for three other buttons if on 'Arm*'
            If .Name <> invProceduresName Then
                UpdateShapeText ActiveSheet, btnName_sponsorLabels, btnHideMsg_sponsorLabels
                UpdateShapeText ActiveSheet, btnName_procedureBasedEffort, btnHideMsg_procedureBasedEffort
                UpdateShapeText ActiveSheet, btnName_cptCodeCheck, btnHideMsg_cptCodeCheck
                UpdateShapeText ActiveSheet, btnName_bdgtAnalysisRec, btnHideMsg_bdgtAnalysisRec
                'UpdateShapeText ActiveSheet, btnName_check, btnHideMsg_check
            Else
                UpdateShapeText ActiveSheet, btnName_procedureBasedEffort, btnHideMsg_procedureBasedEffort
                UpdateShapeText ActiveSheet, btnName_cptCodeCheck, btnHideMsg_cptCodeCheck
            End If
            
            ' 3. Unhide COLUMNs: from second through Chargemaster + 2
            .Range(.Columns(2), .Columns(grid.column_chargemaster + 2)).Hidden = False
    
            ' 4. Unhide COLUMN: Sponsor Procedures for 'Arm_...' sheets and Oncore Procedures for 'Invoices_Procedures' sheet
            If .Name <> invProceduresName Then
                .Columns(grid.column_sponsorProcedures).Hidden = False
            Else
                .Columns(grid.column_onCoreProcedures).Hidden = False
            End If
            
            ' 5. Unhide COLUMNs: from CPT Code + 1 through Budget Rate - 1
            .Range(.Columns(grid.column_cptCode + 1), .Columns(grid.column_budgetRate - 1)).Hidden = False
            
            ' 6. Unhide advanced buttons
            .Columns(grid.column_advancedButtons).Hidden = False
            
            If .Name <> invProceduresName Then
                ' 7. Unhide ROW: Sponsor Visits
                .Rows(grid.row_sponsorVisits).Hidden = False
            
                ' 8. Unhide ROWs: from Sponsor Totals - 2 through First Total Effort - 2
                .Rows((grid.row_sponsorTotals - 2) & ":" & grid.row_firstTotalEffort - 2).Hidden = False
            End If
            
            ' 9. Unhide title specific procedure effort
            .Range(.Columns(grid.column_piEffort), .Columns(grid.column_piEffort + 2)).Hidden = True
            ShowTitleSpecificProcedureEffort
            
        End If
    End With

End Sub

Public Sub ShowSponsorLabels()
'arm_template button

'    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_sponsorProcedures = 0 Or grid.row_sponsorVisits = 0) Then Exit Sub
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_sponsorLabels)
    
    With ActiveSheet
       If btn.TextFrame2.TextRange.Text = btnHideMsg_sponsorLabels Then
            btn.TextFrame2.TextRange.Text = btnShowMsg_sponsorLabels
            .Columns(grid.column_sponsorProcedures).Hidden = True
            .Rows(grid.row_sponsorVisits).Hidden = True
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_sponsorLabels
            .Columns(grid.column_sponsorProcedures).Hidden = False
            .Rows(grid.row_sponsorVisits).Hidden = False
        End If
    End With
End Sub

Public Sub ShowIntrBdgtFees()
'INV_Admin button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGridInvAdmin
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_intrBdgtFee = 0) Then Exit Sub
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_btnIntrBdgtFee)
    
    With ActiveSheet
       If btn.TextFrame2.TextRange.Text = btnHideMsg_btnIntrBdgtFee Then
            btn.TextFrame2.TextRange.Text = btnShowMsg_btnIntrBdgtFee
            .Columns(grid.column_intrBdgtFee).Hidden = True
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_btnIntrBdgtFee
            .Columns(grid.column_intrBdgtFee).Hidden = False
        End If
    End With
End Sub

Public Sub HideNAFees()
'INV_Admin button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGridInvAdmin
    grid.MapSheet ActiveSheet
    
    Dim i As Integer
    Dim feeName As String
    Dim currRow As Integer
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_sponsorFee = 0 Or grid.row_start = 0 Or grid.row_end = 0) Then Exit Sub
    
    ' Set up Error Handler to guarantee Calculation and Screen Updating turn back on
    On Error GoTo CleanExit
    
    'turn off screen updating and autocalculation
    Application.ScreenUpdating = False
    Application.Calculation = xlManual
            
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_btnNAFees)
    
    With ActiveSheet
       If btn.TextFrame2.TextRange.Text = btnHideMsg_btnNAFees Then
            btn.TextFrame2.TextRange.Text = btnShowMsg_btnNAFees
            For i = 1 To grid.row_end - grid.row_start - 1
                currRow = grid.row_start + i
                
                ' Safeguard against cell errors (#REF!, #VALUE!, etc.) crashing the code
                If Not IsError(.Cells(currRow, grid.column_sponsorFee).Value) Then
                    feeName = CStr(.Cells(currRow, grid.column_sponsorFee).Value)
                
                    If LCase(feeName) = "n/a" Or LCase(feeName) = "na" Then
                        .Rows(currRow).Hidden = True
                    End If
                End If
            Next i
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_btnNAFees
            .Rows(grid.row_start & ":" & grid.row_end).Hidden = False
        End If
    End With
    
    ' Exit standard execution before entering cleanup block ---
    On Error GoTo 0 ' Reset error trap

CleanExit:
    ' Restore settings even if an error occurs
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    
    ' Completed the truncated error message box
    If Err.Number <> 0 Then
        MsgBox "An error occurred: " & Err.Description, vbCritical, "Error " & Err.Number
    End If
End Sub

Public Sub HideNARows()
'Bundled_Rates button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    Dim filterText As String
    Dim currRow As Integer
    Dim lastRow As Integer
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_filterText = 0 Or grid.row_firstProcedure = 0 Or grid.row_lastProcedurePlus1 = 0) Then Exit Sub
    
    With ActiveSheet
        .Columns(grid.column_filterText).Hidden = True
    End With
    
    ' Set up Error Handler to guarantee Calculation turns back on
    On Error GoTo CleanExit
    
    'turn off screen updating and autocalculation
    Application.ScreenUpdating = False
    Application.Calculation = xlManual
            
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_btnNARows)
    Dim i As Integer
    
    With ActiveSheet
    
       If btn.TextFrame2.TextRange.Text = btnHideMsg_btnNARows Then
            
            btn.TextFrame2.TextRange.Text = btnShowMsg_btnNARows
            lastRow = grid.row_lastProcedurePlus1 - grid.row_firstProcedure - 1
            If lastRow > 0 Then
                For i = 1 To lastRow
                    currRow = grid.row_firstProcedure + i
                    
                    ' Safeguard against cell errors (#REF!, #VALUE!, etc.) crashing the code
                    If Not IsError(.Cells(currRow, grid.column_filterText).Value) Then
                        filterText = CStr(.Cells(currRow, grid.column_filterText).Value)
                    
                        If LCase(filterText) = "n/a" Or LCase(filterText) = "" Then
                            .Rows(currRow).Hidden = True
                            filterText = ""
                        End If
                    End If
                Next i
            End If
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_btnNARows
            .Rows(grid.row_firstProcedure & ":" & grid.row_lastProcedurePlus1).Hidden = False
        End If
    End With
    
CleanExit:
    ' This section always runs, even if a runtime error occurs above
    Application.ScreenUpdating = True
    Application.Calculation = xlAutomatic
    
    ' If it was a real error, pop up a message box after resetting calculation
    If Err.Number <> 0 Then
        MsgBox "An error occurred: " & Err.Description, vbCritical, "Error " & Err.Number
    End If

End Sub

Public Sub UpdateCAComments()

    Dim i                           As Integer
    Dim patternList                 As Variant
    Dim isInPatternList                  As Boolean
    
    Dim ws                          As Worksheet
    Dim targetSheet                 As Worksheet
    Dim sourceSheet                 As Worksheet
    Dim wbkBillingGrid              As Workbook

    ' billing grid sheet mapping
    Dim column_procedures           As Integer
    Dim row_firstProcedure          As Integer
    Dim row_lastProcedure           As Integer
    Dim column_comments             As Integer
    
    ' ranges
    Dim lookupValue As String
    Dim lookupArray As String
    Dim returnArray As String
    Dim targetCell As Range
    Dim targetFill As Range

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid                        As New clsGrid
    grid.MapSheet ActiveSheet
    Set targetSheet = grid.ws

    ' abandon the sub if the label(s) it requires are missing
    If (grid.row_firstProcedure = 0 Or _
        grid.column_onCoreComments = 0 Or _
        grid.row_lastOncoreProcedurePlus1 = 0 Or _
        grid.column_onCoreProcedures = 0) Then Exit Sub

    Utilities.TurnOffBackground

    
    'Create array of updated coverage comments
    If Not Utilities.TryOpenBillingGrid Then GoTo CleanExit
    
    Set wbkBillingGrid = ActiveWorkbook
    
    patternList = Array("CA_generat*", "Protocol Information", "Billing Designation Legend", "Footnote Legend", "QCT Checklist")
    
    ' Find the first sheet with comments
    For Each ws In wbkBillingGrid.Sheets
        
        isInPatternList = False
        
        ' Test against our pattern
        For i = LBound(patternList) To UBound(patternList)
            If UCase(ws.Name) Like UCase(patternList(i)) Then
                isInPatternList = True
                Exit For ' stop checking patterns
            End If
        Next i
        
        If Not isInPatternList Then
            Set sourceSheet = ws
            Exit For ' Stop searching sheets immediately
        End If
    Next ws
    
    ' if no arm found, exit
    If sourceSheet Is Nothing Then GoTo CleanExit
    
    With sourceSheet
    
        ' map billing grid
        column_procedures = 1
        row_firstProcedure = 5
        row_lastProcedure = .Cells(.Rows.Count, column_procedures).End(xlUp).row
        
        ' Enable error tracker
        On Error GoTo ErrorHandler
        column_comments = WorksheetFunction.Match("Comments", .Rows(2), 0)
        On Error GoTo 0
        
        ' clean billing grid procedures
        Utilities.RemoveFootnotes .Range(.Cells(row_firstProcedure, column_procedures), .Cells(row_lastProcedure, column_procedures))
        Utilities.TrimProcedureDescriptons .Range(.Cells(row_firstProcedure, column_procedures), .Cells(row_lastProcedure, column_procedures))
    
    End With
        
    Set targetCell = targetSheet.Cells(grid.row_firstProcedure, grid.column_onCoreComments)
    Set targetFill = targetCell.Resize(grid.row_lastOncoreProcedurePlus1 - grid.row_firstProcedure, 1)
        
    lookupValue = targetSheet.Cells(grid.row_firstProcedure, grid.column_onCoreProcedures).Address(False, False)
    
    With sourceSheet
    
        lookupArray = .Range(.Cells(row_firstProcedure, column_procedures), .Cells(row_lastProcedure, column_procedures)).Address(True, True, , True)
        returnArray = .Range(.Cells(row_firstProcedure, column_comments), .Cells(row_lastProcedure, column_comments)).Address(True, True, , True)
        
    End With
        
    targetFill.Formula2 = "=xlookup(" & lookupValue & ", " & lookupArray & ", " & returnArray & ", ""***ATTENTION: procedure NOT found on OnCore Calendar***"")"
    targetSheet.Calculate
    targetFill.Value2 = targetFill.Value2
    
CleanExit:

    On Error Resume Next
    If Not wbkBillingGrid Is Nothing Then
        wbkBillingGrid.Close SaveChanges:=False
    End If
    
    Utilities.TurnOnBackground
    Exit Sub
    
ErrorHandler:
    ' 4. Tell the user what went wrong, then pass control to CleanExit
    MsgBox "Macro stopped: The 'Comments' column header could not be found in row 2.", _
           vbCritical, "Column Missing"
    Resume CleanExit
    
End Sub

Public Sub MakeArmDriver()
'arm_template button
        
    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
        
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(Application.Caller)
    
    Dim answer As VbMsgBoxResult
    Dim msg As String
    
    msg = "You are about to make this sheet a driver and might want to save the workbook because " & _
            "if you need to go back, Undo button (Ctrl + Z) will not work to reverse the action. Would you still like to proceed?"
    
    ' Ask the user if they want to proceed
    answer = MsgBox(msg, vbYesNo + vbQuestion, "Confirmation")
    
    ' Check the user's choice
    If answer = vbYes Then
        Utilities.TurnOffBackground
        
        Call mdlDriver.MakeSheetDriver(ActiveSheet)
        
        Utilities.TurnOnBackground
        
        'cals back to auto; change button state
        UpdateShapeText ActiveSheet, btnName_btnCurrSheetCalcsOnly, btnOnMsg_btnCurrSheetCalcsOnly
        
        
        MsgBox "You chose Yes. '" & ActiveSheet.Name & "' sheet is now a driver! " _
        & "Please note that the other Arm(s) will not automatically become dependent on this Arm. " _
        & "Please make sure to make the other Arm(s) dependent on this Arm if necessary."
        
    Else
        ' What to do if they click No
        MsgBox "You chose No. The macro is stopped."
    End If
End Sub

Public Sub MakeArmDependent()
'arm_template button
    
    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
    
    Dim btn As Shape
    Dim wsDependent As Worksheet
    Dim driverSheetName As String
    
    Set btn = ActiveSheet.Shapes(Application.Caller)
    Set wsDependent = ActiveSheet
    
    
    Dim answer As VbMsgBoxResult
    Dim msg As String
    
    msg = "You are about to make this sheet a dependent and might want to save the workbook because " & _
            "if you need to go back, Undo button (Ctrl + Z) will not work to reverse the action. Would you still like to proceed?"
    
    ' Ask the user if they want to proceed
    answer = MsgBox(msg, vbYesNo + vbQuestion, "Confirmation")
        
    ' Check the user's choice
    If answer = vbYes Then
        
        'to prevent enabling boost mode when switched to Arm_*
        Application.EnableEvents = False
    
        frmSelectDriver.Show
        driverSheetName = frmSelectDriver.SelectedSheet
        
        ' Keep showing the form if user selected the exact same sheet
        Do While LCase(driverSheetName) = LCase(wsDependent.Name)
            MsgBox "A sheet cannot be a dependent of itself! Please select a different driver sheet.", _
                   vbExclamation, "Invalid Selection"
            
            ' Unload and reload to refresh the form state if necessary, or just show it again
            Unload frmSelectDriver
            frmSelectDriver.Show
            driverSheetName = frmSelectDriver.SelectedSheet
            
        Loop
        
        'SAFEGUARD: Check if the user actually picked a sheet
        If driverSheetName <> "" Then
            
            Utilities.TurnOffBackground
            
            Call mdlDependent.MakeSheetDependent(wsDependent.Parent.Sheets(driverSheetName), wsDependent)
            Unload frmSelectDriver
            
            'return view back to dependent sheet
            wsDependent.Activate
            
            MsgBox "You chose Yes. '" & wsDependent.Name & "' sheet is now a dependent of '" & driverSheetName & "' sheet! " _
                    & "Please note that '" & driverSheetName & "'will not automatically become a driver. Please make sure to " _
                    & "make '" & driverSheetName & "' a driver if necessary."
        Else
            ' If user hit Exit or X on the UserForm
            Unload frmSelectDriver
            
            'return view back to dependent sheet
            wsDependent.Activate
            
            MsgBox "Selection cancelled. No changes were made.", vbExclamation
        End If
        
        'cals back to auto; change button state
        UpdateShapeText ActiveSheet, btnName_btnCurrSheetCalcsOnly, btnOnMsg_btnCurrSheetCalcsOnly
        Utilities.TurnOnBackground
        
    Else
        ' What to do if they click No
        MsgBox "You chose No. The macro is stopped."
    End If
    
End Sub

Sub ShowBudgetAnalysisRecon()
'arm_template button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    Dim ws As Worksheet
    Dim isSpillError As Boolean
    
    Set ws = ActiveSheet
    grid.MapSheet ws

    ' abandon the sub if the label(s) it requires are missing
    If (grid.row_checkCell = 0 Or _
        grid.row_firstTotalEffort = 0 Or _
        grid.column_onCoreProcedures = 0 Or _
        grid.row_sponsorTotals = 0 Or _
        grid.row_estimatedTotalCost = 0) Then Exit Sub
    
    isSpillError = mdlCheck.CheckForSpillError(ws.Cells(grid.row_checkCell, grid.column_onCoreProcedures))
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_bdgtAnalysisRec)
    
    mdlCheck.InsertRowsForCheckCell
    grid.MapSheet ws
    
    With ws
        If btn.TextFrame2.TextRange.Text = btnShowMsg_bdgtAnalysisRec Then
            btn.TextFrame2.TextRange.Text = btnHideMsg_bdgtAnalysisRec
            'unhide rows
            .Rows(grid.row_checkCell & ":" & grid.row_firstTotalEffort - 2).Hidden = False
            .Rows(grid.row_sponsorTotals - 2 & ":" & grid.row_estimatedTotalCost + 1).Hidden = False
        ElseIf isSpillError Then
            'unhide rows
            .Rows(grid.row_checkCell & ":" & grid.row_firstTotalEffort - 2).Hidden = False
        Else
            btn.TextFrame2.TextRange.Text = btnShowMsg_bdgtAnalysisRec
            'hide rows
            .Rows(grid.row_checkCell & ":" & grid.row_firstTotalEffort - 3).Hidden = True
            .Rows(grid.row_sponsorTotals - 2 & ":" & grid.row_estimatedTotalCost + 1).Hidden = True
        End If
    End With
    
End Sub

Sub ShowTotalEffort()
'arm_template button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    Dim ws As Worksheet
    Dim i As Integer
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_totalEffort)
    
    Set ws = ActiveSheet
    grid.MapSheet ws
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.row_firstTotalEffort = 0 Or grid.row_lastTotalEffort = 0) Then Exit Sub
    
    With ws
        If btn.TextFrame2.TextRange.Text = btnShowMsg_totalEffort Then
            btn.TextFrame2.TextRange.Text = btnHideMsg_totalEffort
            'unhide rows
            .Rows(grid.row_firstTotalEffort - 1).Hidden = False
            .Rows(grid.row_lastTotalEffort + 1).Hidden = False
            
            For i = 0 To 8
                If mdlSalaryCalcs.IsTitleEnabled(ActiveSheet.Parent, i) Then .Rows(grid.row_firstTotalEffort + i).Hidden = False
            Next i
            
        Else
            btn.TextFrame2.TextRange.Text = btnShowMsg_totalEffort
            'hide rows
            
            .Rows(grid.row_firstTotalEffort - 1 & ":" & grid.row_lastTotalEffort + 1).Hidden = True
        End If
    End With
    
End Sub

Sub ShowScratchPad()
'arm_template button

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    Dim ws As Worksheet
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_scratchPad)
    
    Set ws = ActiveSheet
    grid.MapSheet ws
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.row_scratchPadTop = 0 Or grid.row_scratchPadBottomPlus1 = 0) Then Exit Sub

    With ws
        If btn.TextFrame2.TextRange.Text = btnShowMsg_scratchPad Then
            btn.TextFrame2.TextRange.Text = btnHideMsg_scratchPad
            'unhide rows
            .Rows(grid.row_scratchPadTop & ":" & grid.row_scratchPadBottomPlus1).Hidden = False
        Else
            btn.TextFrame2.TextRange.Text = btnShowMsg_scratchPad
            'hide rows
            .Rows(grid.row_scratchPadTop & ":" & grid.row_scratchPadBottomPlus1).Hidden = True
        End If
    End With
    
End Sub

Public Sub UpdateCalendar()
'this is Tool2
End Sub

Public Sub ImportNewArm()
'this will import a new arm
End Sub


