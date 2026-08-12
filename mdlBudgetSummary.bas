Attribute VB_Name = "mdlBudgetSummary"
Option Explicit

Sub SetupBudgetSummary(wkb_template As Workbook, _
                        Sponsor As String, _
                        PI As String, _
                        ProtocolNo As String, _
                        ContractNo As String, _
                        CalendarVersion As String, _
                        ShortTitle As String)
                        
    Call SetProtocolInfo(wkb_template, _
                        Sponsor, _
                        PI, _
                        ProtocolNo, _
                        ContractNo, _
                        CalendarVersion, _
                        ShortTitle)
                        
    Call ArmBudgetSummary(wkb_template, _
                          "Budget Summary")

End Sub

'====================================
'***JAK edited 6/26/26
Private Sub SetProtocolInfo(wkb_template As Workbook, _
                            Sponsor As String, _
                            PI As String, _
                            ProtocolNo As String, _
                            ContractNo As String, _
                            CalendarVersion As String, _
                            ShortTitle As String)
                            
    With wkb_template.Sheets("Budget Summary")
        .Range("C13").Value = Sponsor
        .Range("C8").Value = PI
        .Range("C10").Value = ProtocolNo
        .Range("C11").Value = ContractNo
        
        If ((Len(CalendarVersion) - InStr(CalendarVersion, ")") - 1) > 0) Then
            .Range("C12").Value = Right(CalendarVersion, Len(CalendarVersion) - InStr(CalendarVersion, ")") - 1)
        Else
            .Range("E10").Value = CalendarVersion
        End If
        
        .Range("C7").Value = ShortTitle
        '.Range("E13").Value = DateAdd("m", 2, Date)
    End With
End Sub
'====================================

'***JAK review and edit
'this function writes BUDGET summary of an arm to a table on a destination sheet
Private Sub ArmBudgetSummary(wkb_template As Workbook, _
                            SummarySheet As String)
                                    
    Dim destination_first_column                    As Integer
    Dim destination_number_of_participants_column   As Integer
    Dim CurrentArmRow                               As Integer
    Dim i                                           As Integer
    Dim DepartmentFee                               As Integer
    Dim IndirectRate                                As Integer
    Dim RowsBetweenTotalandFTECalcs                 As Integer
    
    Dim PITrialComp                                 As String
    Dim PIRate                                      As String
    Dim CRCTrialComp                                 As String
    Dim CRCRate                                      As String
    
    Dim FirstArm                                    As Boolean
    
    Dim armGrid                                     As New clsGrid
    
    With wkb_template
    
        FirstArm = True
        DepartmentFee = Application.WorksheetFunction.IfNa(.Sheets(SummarySheet).Range("$E$12").Value, 0)
        IndirectRate = Application.WorksheetFunction.IfNa(.Sheets(SummarySheet).Range("$E$9").Value, 0)
        CurrentArmRow = 29                              'Hard coded frist row with arm info, consider replacing
        RowsBetweenTotalandFTECalcs = 9
    
        For i = 1 To .Sheets.Count
            If Left(.Sheets(i).Name, 4) = "Arm_" And .Sheets(i).Name <> "Arm_Template" Then
        
                armGrid.MapSheet .Sheets(i)
                If FirstArm = False Then                'Insert a new arm row if this is not the First Arm
                    .Sheets(SummarySheet).Rows(CurrentArmRow - 1).Copy
                    .Sheets(SummarySheet).Rows(CurrentArmRow).Insert shift:=xlDown
                    .Sheets(SummarySheet).Rows(CurrentArmRow + RowsBetweenTotalandFTECalcs - 1).Copy
                    .Sheets(SummarySheet).Rows(CurrentArmRow + RowsBetweenTotalandFTECalcs).Insert shift:=xlDown
                End If
                'Arm Summary
                .Sheets(SummarySheet).Cells(CurrentArmRow, 2).Value = .Sheets(i).Name
                '"=concat(" & Chr(34) & Right(arm_sheet_name, Len(arm_sheet_name) - 15) & Chr(34) & "," & Chr(34) & " - " & Chr(34) & ", " _
                                                                            & wkb.Sheets(arm_sheet_name).Cells(arm_name_row, arm_name_col).Address(external:=True) & ")
                .Sheets(SummarySheet).Cells(CurrentArmRow, 3).Formula = "=" & .Sheets(i).Cells(armGrid.row_intrBdgtTotals, armGrid.column_horizontalTotals).Address(external:=True)
               
                'FTE Calc
                .Sheets(SummarySheet).Cells(CurrentArmRow + RowsBetweenTotalandFTECalcs, 2).Value = .Sheets(i).Name
                PIRate = .Sheets(i).Cells(armGrid.row_firstAdminEffort + 1, armGrid.column_budgetRate).Address(True, True, xlA1, True)
                PITrialComp = "(" & .Sheets(i).Cells(armGrid.row_firstAdminEffort + 1, armGrid.column_horizontalTotals).Address(True, True, xlA1, True) & "+" & _
                              .Sheets(i).Cells(armGrid.row_beginEffortSubtotals + 1, armGrid.column_horizontalTotals).Address(True, True, xlA1, True) & "*" & PIRate & ")"
                .Sheets(SummarySheet).Cells(CurrentArmRow + RowsBetweenTotalandFTECalcs, 3).Formula = _
                                                                            "=if($i$19=""No""," _
                                                                            & PITrialComp & "/(" & PIRate & "*2088)," _
                                                                            & PITrialComp & " * ($i$22/$i$21) /(" & PIRate & " * 2088) )"
                CRCRate = .Sheets(i).Cells(armGrid.row_firstAdminEffort + 4, armGrid.column_budgetRate).Address(True, True, xlA1, True)
                CRCTrialComp = "(" & .Sheets(i).Cells(armGrid.row_firstAdminEffort + 4, armGrid.column_horizontalTotals).Address(True, True, xlA1, True) & "+" & _
                                .Sheets(i).Cells(armGrid.row_beginEffortSubtotals + 3, armGrid.column_horizontalTotals).Address(True, True, xlA1, True) & "*" & CRCRate & ")"
                .Sheets(SummarySheet).Cells(CurrentArmRow + RowsBetweenTotalandFTECalcs, 4).Formula = _
                                                                            "=if($i$19=""No""," _
                                                                            & CRCTrialComp & "/(" & CRCRate & "*2088)," _
                                                                            & CRCTrialComp & " * ($i$22/$i$21) /(" & CRCRate & " * 2088) )"
                
                CurrentArmRow = CurrentArmRow + 1
                RowsBetweenTotalandFTECalcs = RowsBetweenTotalandFTECalcs + 1
                FirstArm = False
                
            End If
        Next
    
    End With
    
End Sub
    
'    With wkb.Sheets(destination_sheet_name)
'
'        'add arm name
'        .Cells(destination_sheet_cur_row, destination_first_column).Formula = "=concat(" & Chr(34) & Right(arm_sheet_name, Len(arm_sheet_name) - 15) & Chr(34) & "," & Chr(34) & " - " & Chr(34) & ", " _
'                                                                            & wkb.Sheets(arm_sheet_name).Cells(arm_name_row, arm_name_col).Address(external:=True) & ")"
'
'        'pull per patient costs from arm
'        .Cells(destination_sheet_cur_row, destination_first_column + 1).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row, source_grand_arm_totals_column).Address(external:=True)
'        .Cells(destination_sheet_cur_row, destination_first_column + 2).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 1, source_grand_arm_totals_column).Address(external:=True)
'
'        .Cells(destination_sheet_cur_row, destination_first_column + 3).Formula = "=" _
'                                                                & Cells(destination_sheet_cur_row, destination_first_column + 1).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
'                                                                & "+" _
'                                                                & Cells(destination_sheet_cur_row, destination_first_column + 2).Address(RowAbsolute:=False, ColumnAbsolute:=False)
'
'        .Cells(destination_sheet_cur_row, destination_first_column + 4).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 3, source_grand_arm_totals_column).Address(external:=True)
'        .Cells(destination_sheet_cur_row, destination_first_column + 5).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 4, source_grand_arm_totals_column).Address(external:=True)
'
'        .Cells(destination_sheet_cur_row, destination_first_column + 6).Formula = "=" _
'                                                                & Cells(destination_sheet_cur_row, destination_first_column + 3).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
'                                                                & "+" _
'                                                                & Cells(destination_sheet_cur_row, destination_first_column + 4).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
'                                                                & "+" _
'                                                                & Cells(destination_sheet_cur_row, destination_first_column + 5).Address(RowAbsolute:=False, ColumnAbsolute:=False)
'
'        'pull BCH OAK costs from arm
'        .Cells(destination_sheet_cur_row, destination_first_column + 14).Formula = "=" _
'                                                                & "SUM(" _
'                                                                & wkb.Sheets(arm_sheet_name).Range(wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row, source_bch_portion_arm_totals_column), _
'                                                                                                    wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 1, source_bch_portion_arm_totals_column)).Address(external:=True) _
'                                                                & ")*" & destination_number_of_participants_cell
'
'
'        .Cells(destination_sheet_cur_row, destination_first_column + 15).Formula = "=" _
'                                                                & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 3, source_bch_portion_arm_totals_column).Address(external:=True) _
'                                                                & " * " & destination_number_of_participants_cell
'
'        .Cells(destination_sheet_cur_row, destination_first_column + 16).Formula = "=" _
'                                                                & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 4, source_bch_portion_arm_totals_column).Address(external:=True) _
'                                                                & " * " & destination_number_of_participants_cell
'
'        .Cells(destination_sheet_cur_row, destination_first_column + 17).Formula = "=" _
'                                                                & "sum(" & Cells(destination_sheet_cur_row, destination_first_column + 14).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
'                                                                & ":" & Cells(destination_sheet_cur_row, destination_first_column + 16).Address(RowAbsolute:=False, ColumnAbsolute:=False) & ")"
'
'    End With
'End Sub

'***JAK review and edit
'this function writes EFFORT summary of an arm to a table on a destination sheet
'Chr(34) - "
'Private Sub get_arm_effort_summary(wkb As Workbook, _
'                                    destination_sheet_name As String, _
'                                    arm_sheet_name As String, _
'                                    destination_sheet_cur_row As Integer, _
'                                    arm_name_row As Integer, _
'                                    arm_first_total_effort_row As Integer, _
'                                    arm_first_total_effort_col As Integer, _
'                                    first_inflated_rate_row As Integer, _
'                                    inflated_rate_col As Integer)
'
'    With wkb.Worksheets(destination_sheet_name)
'
'        'add arm name
'        .Cells(destination_sheet_cur_row, 2).Formula = "=" & Cells(arm_name_row, 2).Address(RowAbsolute:=True, ColumnAbsolute:=True)
'
'        'add roles and rates
'        '=CONCAT("Total PI Effort, hours | ", DOLLAR('Arm_Template'!$AJ$22),"/hr")
'        '=CONCAT("Total CRC Effort, hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
'        '=CONCAT("of Total CRC Effort Directly Budgeted, hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
'        '=CONCAT("of Total CRC Effort Indirectly Budgeted (Budget Surplus/Deficit), hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
'        '=CONCAT("Total NP/Research Nurse Effort, hours | ", DOLLAR('Arm_Template'!$AJ$24),"/hr")
'        '=CONCAT("Total PPM Effort, hours, | ", DOLLAR('Arm_Template'!$AJ$25),"/hr")
'        '=CONCAT("Total Lead CRC Effort, hours | ", DOLLAR('Arm_Template'!$AJ$26),"/hr")
'        '=CONCAT("Total Post Award Effort, hours | ", DOLLAR('Arm_Template'!$AJ$27),"/hr")
'
'        .Cells(destination_sheet_cur_row + 1, 2).Formula = "=CONCAT(" & Chr(34) & "Total PI Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 2, 2).Formula = "=CONCAT(" & Chr(34) & "Total CRC Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 3, 2).Formula = "=CONCAT(" & Chr(34) & "of Total CRC Effort Directly Budgeted, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 4, 2).Formula = "=CONCAT(" & Chr(34) & "of Total CRC Effort Indirectly Budgeted (Budget Surplus/Deficit), hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 5, 2).Formula = "=CONCAT(" & Chr(34) & "Total NP/Research Nurse Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 2, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 6, 2).Formula = "=CONCAT(" & Chr(34) & "Total PPM Effort, hours, | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 3, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 7, 2).Formula = "=CONCAT(" & Chr(34) & "Total Lead CRC Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 4, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'        .Cells(destination_sheet_cur_row + 8, 2).Formula = "=CONCAT(" & Chr(34) & "Total Post Award Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
'            & Cells(first_inflated_rate_row + 5, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
'
'
'        'pull Study Team's effort from arm sheet - effort per arm per patient
'        .Cells(destination_sheet_cur_row + 1, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 2, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 1, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 3, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 2, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 4, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 3, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 5, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 4, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 6, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 5, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 7, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 6, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 8, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 7, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
'
'        'link number of patients for arm to number of patients listed in the "per arm budget summary" section
'        .Cells(destination_sheet_cur_row + 1, 4).Formula = "=" & Cells(arm_name_row, 9).Address(RowAbsolute:=True, ColumnAbsolute:=True)
'
'        'calculate total Study Team's effort for arm - effort per arm for all patients
'        .Cells(destination_sheet_cur_row + 1, 5).Formula = "=" & Cells(destination_sheet_cur_row + 1, 4).Address & "*" & Cells(destination_sheet_cur_row + 1, 3).Address(RowAbsolute:=False, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 1, 5).Copy
'        .Range(.Cells(destination_sheet_cur_row + 2, 5), .Cells(destination_sheet_cur_row + 8, 5)).PasteSpecial xlPasteFormulas
'        Application.CutCopyMode = False 'Clears Excel Cut/Copy
'
'        'calculate total Study Team's effort for arm - effort per arm for all patients
'        .Cells(destination_sheet_cur_row + 1, 8).Formula = "=" & Cells(destination_sheet_cur_row + 1, 7).Address & "*" & Cells(destination_sheet_cur_row + 1, 6).Address(RowAbsolute:=False, ColumnAbsolute:=False)
'        .Cells(destination_sheet_cur_row + 1, 8).Copy
'        .Range(.Cells(destination_sheet_cur_row + 2, 8), .Cells(destination_sheet_cur_row + 8, 8)).PasteSpecial xlPasteFormulas
'        Application.CutCopyMode = False 'Clears Excel Cut/Copy
'    End With
'End Sub
'



