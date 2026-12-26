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

            MsgBox "Calculating " & ActiveSheet.name & " (current worksheet only). All other worksheets are paused.", vbInformation, "Excel Speed Boost - ON"
            
        Else
            btn.TextFrame2.TextRange.Text = btnOnMsg_btnCurrSheetCalcsOnly
            
            ' Enable auto calculation mode
            Application.Calculation = xlCalculationAutomatic
        
        '    ' Show any cross-out / stale formatting lines
        '    Application.FormatStaleValues = True

            MsgBox "Calculation mode restored. All worksheets updating in real time.", vbInformation, "Excel Speed Boost - OFF"
        End If
    End With
    
    Utilities.WakeUpSpecificButtons
    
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
            .Rows("8:28").Hidden = False
        Else
            btn.TextFrame2.TextRange.Text = btnShowMsg_btnRevCodeTable
            .Rows("8:28").Hidden = True
        End If
    End With

    Utilities.WakeUpSpecificButtons

End Sub

Public Sub ShowCPTCodeCheck(Optional isCalledByCheckAndRunButtonSub As Boolean)
' Arm_*, INV_Procedures, and Bundle Rates sheet button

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
            .Columns(grid.column_chargemaster - 1).Resize(, 4).Hidden = True
        Else
            btn.TextFrame2.TextRange.Text = btnHideMsg_cptCodeCheck
            .Columns(grid.column_chargemaster - 1).Resize(, 4).Hidden = False
        End If
    End With
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
End Sub

Public Sub ShowProcedureEffort(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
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

Public Sub ShowFeeEffort(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
End Sub

Public Sub ShowStudyTeamView(Optional isCalledByCheckAndRunButtonSub As Boolean)
' this sub is for study team view buttons on Arm_*, INV_Admin, and INV_Procedures

'    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If
    
    ' this call is needed to make the 'Unhide All (Reset View)' caption show in two rows
    mdlConstants.InitializeConstants
    
    Utilities.TurnOffBackground

    If ActiveSheet.name = invAdminName Then
        ShowStudyTeamView_InvAdim
    ElseIf ActiveSheet.name = invProceduresName Then
        ShowStudyTeamView_InvProcedures
    Else
        ShowStudyTeamView_Arms
    End If
    
    Utilities.TurnOnBackground
    
    ' this call is needed to show buttons in case they randomly disappear from view
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If

End Sub

Private Sub ShowStudyTeamView_InvAdim()
' INV_Admin button
    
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
        grid.column_sponsorFee = 0 Or _
        grid.column_sponsorRate = 0) Then Exit Sub

    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_studyTeamView)
    
    Dim i As Integer
    Dim currRow As Integer
    Dim feeName As String
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView Then
                        
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnHideMsg_studyTeamView
            
            ' 2. Hide from 'Internal Budget Fee' through 'Fee Table Comment' columns
            .Range(.Columns(grid.column_intrBdgtFee), .Columns(grid.column_feeTableComment)).Hidden = True
            
            ' 3. Unhide three sets of columns: 'Comments', 'Sponsor Rate', and columns from 'Budget Rate' through 'Frequency'
            .Columns(grid.column_intrBdgtFee + 1).Hidden = False
            .Columns(grid.column_sponsorRate).Hidden = False
            .Columns(grid.column_budgetRate).Resize(, 3).Hidden = False
            
            ' 4. click three buttons
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, True, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_btnNAFees, True, btnShowMsg_btnNAFees, btnHideMsg_btnNAFees)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_btnIntrBdgtFee, True, btnShowMsg_btnIntrBdgtFee, btnHideMsg_btnIntrBdgtFee)
            
            ' 5. Hide Totals row
            .Rows(grid.row_end + 1).Hidden = True

        Else
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView
            
            ' 2. Unhide from 'Internal Budget Fee' through 'Fee Table Comment' columns except Effort columns
            .Range(.Columns(grid.column_intrBdgtFee), .Columns(grid.column_firstEffort - 1)).Hidden = False
            .Range(.Columns(grid.column_sponsorRate), .Columns(grid.column_feeTableComment)).Hidden = False
            
            ' 3. click three buttons
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_btnNAFees, False, btnShowMsg_btnNAFees, btnHideMsg_btnNAFees)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_btnIntrBdgtFee, False, btnShowMsg_btnIntrBdgtFee, btnHideMsg_btnIntrBdgtFee)
            
            ' 4. Unhide Totals row
            .Rows(grid.row_end + 1).Hidden = False

        End If
    End With

End Sub

Private Sub ShowStudyTeamView_InvProcedures()
' INV_Procedures button
    
    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_chargemaster = 0 Or _
        grid.column_cptCode = 0 Or _
        grid.column_budgetRate = 0 Or _
        grid.column_advancedButtons = 0 Or _
        grid.row_beginEffortSubtotals = 0 Or _
        grid.row_endEffortSubtotals = 0 Or _
        grid.column_piEffort = 0 Or _
        grid.column_onCoreProcedures = 0 Or _
        grid.column_horizontalTotals = 0) Then Exit Sub
        
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_studyTeamView)
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView Then
                        
            ' 1. Change button caption
            btn.TextFrame2.TextRange.Text = btnHideMsg_studyTeamView

            ' 2. Hide from 'Oncore Procedures' through 'Budget Rate' columns
            .Range(.Columns(grid.column_onCoreProcedures), .Columns(grid.column_budgetRate)).Hidden = True
            
            ' 3. Unhide four sets of columns: 'Comments', 'CPT Code', 'Accepted Sponsor Rate', and 'Budget Rate' through 'Totals' columns
            .Columns(grid.column_cptCode - 1).Hidden = False
            .Columns(grid.column_cptCode).Hidden = False
            .Columns(grid.column_budgetRate - 2).Hidden = False
            .Range(.Columns(grid.column_budgetRate), .Columns(grid.column_horizontalTotals)).Hidden = False
                                   
            ' 4. click two buttons
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_cptCodeCheck, True, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, True, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)

            ' 5. Hide advanced buttons
            .Columns(grid.column_advancedButtons).Hidden = True
                        
        Else
            ' 1. change button caption
            btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView
            
            ' 2. Unhide columns from 'Oncore Procedures' through 'Totals' except PI, CRC, and Nurse Effort
            .Range(.Columns(grid.column_onCoreProcedures), .Columns(grid.column_piEffort - 1)).Hidden = False
            .Range(.Columns(grid.column_piEffort + 3), .Columns(grid.column_horizontalTotals)).Hidden = False
            
            ' 3. click two buttons
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_cptCodeCheck, False, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
            
            ' 4. Unhide advanced buttons
            .Columns(grid.column_advancedButtons).Hidden = False
                            
        End If
    End With

End Sub

Private Sub ShowStudyTeamView_Arms()
' Arm_* button
    
    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim procedureEffortRng As Range
    Dim effortSum As Variant

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    ' abandon the sub if the label(s) it requires are missing
    If (grid.column_advancedButtons = 0 Or _
        grid.column_budgetRate = 0 Or _
        grid.column_chargemaster = 0 Or _
        grid.column_cptCode = 0 Or _
        grid.column_onCoreProcedures = 0 Or _
        grid.column_piEffort = 0 Or _
        grid.column_sponsorProcedures = 0 Or _
        grid.row_beginEffortSubtotals = 0 Or _
        grid.row_checkCell = 0 Or _
        grid.row_endEffortSubtotals = 0 Or _
        grid.row_estimatedTotalCost = 0 Or _
        grid.row_firstProcedure = 0 Or _
        grid.row_firstTotalEffort = 0 Or _
        grid.row_lastTotalEffort = 0 Or _
        grid.row_scratchPadBottomPlus1 = 0 Or _
        grid.row_scratchPadTop = 0 Or _
        grid.row_sponsorTotals = 0 Or _
        grid.row_sponsorVisits = 0) Then Exit Sub
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(btnName_studyTeamView)
    
    With ActiveSheet
        If btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView Then
            
            ' 1. unfreeze panes and remove split
            Utilities.UnfreezeAndRemoveSplit
            
            ' 2. Change button caption
            btn.TextFrame2.TextRange.Text = btnHideMsg_studyTeamView
            
            ' 3. Hide from 'Sponsor Procedures' through 'Budget Rate' columns
            .Range(.Columns(grid.column_sponsorProcedures), .Columns(grid.column_budgetRate)).Hidden = True
            
            ' 4. Unhide four columns: 'Comments', 'CPT Code', 'Accepted Sponsor Rate', and 'Budget Rate'
            .Columns(grid.column_cptCode - 1).Hidden = False
            .Columns(grid.column_cptCode).Hidden = False
            .Columns(grid.column_budgetRate - 2).Hidden = False
            .Columns(grid.column_budgetRate).Hidden = False
            
            ' 5. Click six buttons
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_cptCodeCheck, True, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_sponsorLabels, True, btnShowMsg_sponsorLabels, btnHideMsg_sponsorLabels)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, True, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_bdgtAnalysisRec, True, btnShowMsg_bdgtAnalysisRec, btnHideMsg_bdgtAnalysisRec)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_scratchPad, True, btnShowMsg_scratchPad, btnHideMsg_scratchPad)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_totalEffort, True, btnShowMsg_totalEffort, btnHideMsg_totalEffort)

            ' 6. Hide 'Advanced Buttons' column
            .Columns(grid.column_advancedButtons).Hidden = True
            
            ' 7. If budget has minutes in procedures, click 'Show Effort Based Costs' and 'Show Total Effort' buttons
            
            ' check additional required lables and proceed only if they are available
            If Not (grid.column_firstVisit = 0 Or _
                    grid.column_lastVisitPlus1 = 0) Then
                
                Set procedureEffortRng = .Range(.Cells(grid.row_beginEffortSubtotals + 1, grid.column_firstVisit), _
                                                .Cells(grid.row_endEffortSubtotals, grid.column_lastVisitPlus1 - 1))
                                                
                effortSum = Application.Sum(procedureEffortRng)
                
                If Not IsError(effortSum) Then
                    effortSum = Round(CDbl(effortSum), 4)
                    
                    If effortSum <> 0 Then
                        Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
                        Call Utilities.CheckAndRunButton(ActiveSheet, btnName_totalEffort, False, btnShowMsg_totalEffort, btnHideMsg_totalEffort)
                    End If
                End If
                
            End If
            
            ' 8. Freeze panes
            .Cells(1, 1).Select
            .Cells(grid.row_firstProcedure, grid.column_budgetRate + 1).Select
            ActiveWindow.FreezePanes = True

        Else
            ' 1. unfreeze panes and remove split
            Utilities.UnfreezeAndRemoveSplit
            
            ' 2. change button caption
            btn.TextFrame2.TextRange.Text = btnShowMsg_studyTeamView
            
            ' 3. Unhide columns from 'Sponsor Procedures' through 'Budget Rate' except PI, CRC, and Nurse Effort
            .Range(.Columns(grid.column_sponsorProcedures), .Columns(grid.column_piEffort - 1)).Hidden = False
            .Range(.Columns(grid.column_piEffort + 3), .Columns(grid.column_budgetRate)).Hidden = False
            
            ' 4. Click six buttons
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_cptCodeCheck, False, btnShowMsg_cptCodeCheck, btnHideMsg_cptCodeCheck)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_sponsorLabels, False, btnShowMsg_sponsorLabels, btnHideMsg_sponsorLabels)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_procedureBasedEffort, False, btnShowMsg_procedureBasedEffort, btnHideMsg_procedureBasedEffort)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_bdgtAnalysisRec, False, btnShowMsg_bdgtAnalysisRec, btnHideMsg_bdgtAnalysisRec)
            
            ' Two stay hidden
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_scratchPad, True, btnShowMsg_scratchPad, btnHideMsg_scratchPad)
            Call Utilities.CheckAndRunButton(ActiveSheet, btnName_totalEffort, True, btnShowMsg_totalEffort, btnHideMsg_totalEffort)
                        
            ' 5. Unhide advanced buttons
            .Columns(grid.column_advancedButtons).Hidden = False
            
            ' 6. If budget has minutes in procedures, click 'Show Total Effort' button
            
            ' check additional required lables and proceed only if they are available
            If Not (grid.column_firstVisit = 0 Or _
                grid.column_lastVisitPlus1 = 0) Then
            
                Set procedureEffortRng = .Range(.Cells(grid.row_beginEffortSubtotals + 1, grid.column_firstVisit), _
                                                .Cells(grid.row_endEffortSubtotals, grid.column_lastVisitPlus1 - 1))
                
                effortSum = Application.Sum(procedureEffortRng)
                
                If Not IsError(effortSum) Then
                    effortSum = Round(CDbl(effortSum), 4)
                    
                    If effortSum <> 0 Then
                        Call Utilities.CheckAndRunButton(ActiveSheet, btnName_totalEffort, False, btnShowMsg_totalEffort, btnHideMsg_totalEffort)
                    Else
                        Call Utilities.CheckAndRunButton(ActiveSheet, btnName_totalEffort, True, btnShowMsg_totalEffort, btnHideMsg_totalEffort)
                    End If
                End If
            End If
            
        End If
    End With

End Sub

Public Sub ShowSponsorLabels(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    If (grid.column_sponsorProcedures = 0 Or _
        grid.row_sponsorVisits = 0) Then Exit Sub
    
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
End Sub

Public Sub ShowIntrBdgtFees(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
End Sub

Public Sub HideNAFees(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    If (grid.column_sponsorFee = 0 Or _
        grid.row_start = 0 Or _
        grid.row_end = 0) Then Exit Sub
    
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
                If Not IsError(.Cells(currRow, grid.column_sponsorFee).value) Then
                    feeName = CStr(.Cells(currRow, grid.column_sponsorFee).value)
                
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
End Sub

Public Sub HideNARows(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
                    If Not IsError(.Cells(currRow, grid.column_filterText).value) Then
                        filterText = CStr(.Cells(currRow, grid.column_filterText).value)
                    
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If

End Sub

Public Sub UpdateCAComments()

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
    
    Dim wasAutoSaveOn As Boolean
    Utilities.SetAutoSave False, wasAutoSaveOn
    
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
            If UCase(ws.name) Like UCase(patternList(i)) Then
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
    
    Utilities.WakeUpSpecificButtons
    Utilities.SetAutoSave True, wasAutoSaveOn
    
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
    
    Dim wasAutoSaveOn As Boolean
    Utilities.SetAutoSave False, wasAutoSaveOn
    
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
        Utilities.UpdateShapeText ActiveSheet, btnName_btnCurrSheetCalcsOnly, btnOnMsg_btnCurrSheetCalcsOnly
        
        
        MsgBox "You chose Yes. '" & ActiveSheet.name & "' sheet is now a driver! " _
        & "Please note that the other Arm(s) will not automatically become dependent on this Arm. " _
        & "Please make sure to make the other Arm(s) dependent on this Arm if necessary."
        
    Else
        ' What to do if they click No
        MsgBox "You chose No. The macro is stopped."
    End If
    
    Utilities.WakeUpSpecificButtons
    Utilities.SetAutoSave True, wasAutoSaveOn
    
End Sub

Public Sub MakeArmDependent()
'arm_template button
    
    ' Safeguard Application.Caller against being run from F5 or Alt+F8
    If TypeName(Application.Caller) <> "String" Then
        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
        Exit Sub
    End If
    
    Dim wasAutoSaveOn As Boolean
    Utilities.SetAutoSave False, wasAutoSaveOn
    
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
        Do While LCase(driverSheetName) = LCase(wsDependent.name)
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
            
            MsgBox "You chose Yes. '" & wsDependent.name & "' sheet is now a dependent of '" & driverSheetName & "' sheet! " _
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
        Utilities.UpdateShapeText ActiveSheet, btnName_btnCurrSheetCalcsOnly, btnOnMsg_btnCurrSheetCalcsOnly
        Utilities.TurnOnBackground
        
    Else
        ' What to do if they click No
        MsgBox "You chose No. The macro is stopped."
    End If
    
    Utilities.WakeUpSpecificButtons
    Utilities.SetAutoSave True, wasAutoSaveOn
    
End Sub

Public Sub ShowBudgetAnalysisRecon(Optional isCalledByCheckAndRunButtonSub As Boolean)
' arm_template button
' this sub calls to add/remove/add rows in the process and requires handling autosave

    ' Safeguard Application.Caller against being run from F5 or Alt+F8
'    If TypeName(Application.Caller) <> "String" Then
'        MsgBox "This macro must be run by clicking an on-sheet button.", vbExclamation
'        Exit Sub
'    End If

    Dim wasAutoSaveOn As Boolean
    Utilities.SetAutoSave False, wasAutoSaveOn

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
    
    ' this answers whether there is a spill error in the 'check' cell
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
    Utilities.SetAutoSave True, wasAutoSaveOn
    
End Sub

Public Sub ShowTotalEffort(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    If (grid.row_firstTotalEffort = 0 Or _
        grid.row_lastTotalEffort = 0) Then Exit Sub
    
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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
End Sub

Public Sub ShowScratchPad(Optional isCalledByCheckAndRunButtonSub As Boolean)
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
    If (grid.row_scratchPadTop = 0 Or _
        grid.row_scratchPadBottomPlus1 = 0) Then Exit Sub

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
    
    If Not isCalledByCheckAndRunButtonSub Then
        Utilities.WakeUpSpecificButtons
    End If
    
End Sub

Public Sub UpdateCalendar()
'this is Tool2

    ' Hide Label column and row
    With ActiveSheet
        .Columns(1).Hidden = True
        .Rows(1).Hidden = True
    End With

    Dim wasAutoSaveOn As Boolean
    Utilities.SetAutoSave False, wasAutoSaveOn
    
    tool2_UpdateIntBdgtGridToOncore True

    Utilities.SetAutoSave True, wasAutoSaveOn

End Sub

Public Sub ImportNewArm()
'this will import a new arm

    Dim wasAutoSaveOn As Boolean
    Utilities.SetAutoSave False, wasAutoSaveOn
    
    

    Utilities.SetAutoSave True, wasAutoSaveOn

End Sub


