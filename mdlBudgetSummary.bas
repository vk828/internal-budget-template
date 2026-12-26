Attribute VB_Name = "mdlBudgetSummary"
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

Sub ResetMainTable(changedCellRng As Range)
' this sub helps manage dropdowns for 1)funding type, 2)unit, and 3)subunit as well as
' sets font color of the dropdowns requiring user input red

    Dim grid As New clsGridBudgetSummary
    Dim originalFontColor As Long
    Dim actionFontColor As Long
    Dim defaultDropdownValue As String
    Dim targetCellsRng As Range
    Dim cell As Range
    
    ' if more than one cell is changed, do nothing
    If changedCellRng.Cells.CountLarge > 1 Then Exit Sub

    grid.MapSheet changedCellRng.Parent.Parent
    
    originalFontColor = RGB(58, 56, 56) ' #3A3838
    actionFontColor = RGB(255, 0, 0)
    
    defaultDropdownValue = "Select"
    
    ' safety check
    If (grid.rng_dropdown1 Is Nothing Or grid.rng_dropdown2 Is Nothing Or _
        grid.rng_dropdown3 Is Nothing Or grid.rng_dropdown4 Is Nothing Or _
        grid.rng_dropdown5 Is Nothing Or grid.rng_dropdown6 Is Nothing Or _
        grid.rng_dropdown7 Is Nothing Or grid.rng_pi Is Nothing) Then Exit Sub
    
    Set targetCellsRng = Union(grid.rng_dropdown1, grid.rng_dropdown2, _
                                grid.rng_dropdown3, grid.rng_dropdown4, _
                                grid.rng_dropdown5, grid.rng_dropdown6, _
                                grid.rng_dropdown7, grid.rng_pi)
                                    
    'do the following only if a changed cell is one of the eight
    If Not Intersect(changedCellRng, targetCellsRng) Is Nothing Then
        
        On Error GoTo CleanExit
        Application.EnableEvents = False
        
        'reset 2nd and 3rd dropdowns if 1st dropdown is changed
        If Not Intersect(changedCellRng, grid.rng_dropdown1) Is Nothing Then
            grid.rng_dropdown2.value = defaultDropdownValue
            grid.rng_dropdown3.value = defaultDropdownValue
        End If
        
        'reset 3rd dropdown if 2nd dropdown is changed
        If Not Intersect(changedCellRng, grid.rng_dropdown2) Is Nothing Then
            grid.rng_dropdown3.value = defaultDropdownValue
        End If
        
        'reset font colors for all dropdowns
        For Each cell In targetCellsRng
            If (cell.value = defaultDropdownValue) Then
                cell.Font.color = actionFontColor
            Else
                cell.Font.color = originalFontColor
            End If
        Next cell
        
    End If

CleanExit:
    Application.EnableEvents = True
End Sub

Sub SetupBudgetSummary(wkb_template As Workbook, _
                        Sponsor As String, _
                        PI As String, _
                        ProtocolNo As String, _
                        ContractNo As String, _
                        CalendarVersion As String, _
                        ShortTitle As String)
                        
    Call AddStudyInfo(wkb_template, _
                        Sponsor, _
                        PI, _
                        ProtocolNo, _
                        ContractNo, _
                        CalendarVersion, _
                        ShortTitle)
                        
    Call AddArmSummary(wkb_template)

End Sub

Private Sub AddStudyInfo(wkb_template As Workbook, _
                            Sponsor As String, _
                            PI As String, _
                            ProtocolNo As String, _
                            ContractNo As String, _
                            CalendarVersion As String, _
                            ShortTitle As String)

    Dim grid As New clsGridBudgetSummary
    grid.MapSheet wkb_template
    
    grid.rng_sponsor.value = Sponsor
    grid.rng_pi.value = PI
    grid.rng_oncoreNumber.value = ProtocolNo
    grid.rng_pCaNumber.value = ContractNo
    
    If InStr(CalendarVersion, "Budget Version") > 0 Then CalendarVersion = Trim(Left(CalendarVersion, InStr(CalendarVersion, "Budget Version") - 1))
    
    If ((Len(CalendarVersion) - InStr(CalendarVersion, ")") - 1) > 0) Then
        grid.rng_protocolVersion.value = Right(CalendarVersion, Len(CalendarVersion) - InStr(CalendarVersion, ")") - 1)
    Else
        grid.rng_protocolVersion.value = CalendarVersion
    End If
    
    grid.rng_shortTitle.value = ShortTitle
    grid.rng_startDate.value = DateSerial(Year(Date), Month(Date) + 2, 1)
End Sub

Private Sub AddArmSummary(wkb As Workbook)

    AddArmCost wkb
    AddArmEffort wkb

End Sub

Private Sub AddArmCost(wkb As Workbook)

    Dim wsSummary As Worksheet
    Dim wsArm As Worksheet
    Dim armNameRng As Range
    
    Dim gridSummary As New clsGridBudgetSummary
    Dim gridArm As New clsGrid

    Dim i As Integer
    
    Dim currRow As Integer

    gridSummary.MapSheet wkb
    
    Set wsSummary = wkb.Worksheets(budgetSummaryName)
    'unhide template row
    wsSummary.Rows(gridSummary.row_costTemplate).Hidden = False
    
    i = 0
    
    For Each wsArm In wkb.Worksheets
        If LCase(Left(wsArm.name, 4)) = "arm_" And Not LCase(Left(wsArm.name, 12)) = "arm_template" Then
            gridArm.MapSheet wsArm
            gridSummary.MapSheet wkb
            i = i + 1
            If i = 1 Then
                currRow = gridSummary.row_firstCost + 1
            Else
                With wsSummary
                    With .Rows(gridSummary.row_costTemplate)
                        .Copy
                        .Insert Shift:=xlDown
                        ' Clear the clipboard march ants line
                        Application.CutCopyMode = False
                    End With
                    
                    currRow = gridSummary.row_costTemplate
                    
                    'clear label
                    .Cells(currRow, 1).Clear
                End With
            End If
            
            
            With gridArm.ws
                Set armNameRng = .Cells(gridArm.row_armName, gridArm.column_onCoreProcedures)
                wsSummary.Cells(currRow, gridSummary.column_armName).Formula2 = mdlFormulas.BuildBdgtSummArmNameFormula(armNameRng)
                wsSummary.Cells(currRow, gridSummary.column_totalCost).Formula2 = "=" & .Cells(gridArm.row_sponsorTotals, gridArm.column_horizontalTotals).Address(external:=True)
            End With
        End If
    Next wsArm
    
    gridSummary.MapSheet wkb
    
    'hide template row
    wsSummary.Rows(gridSummary.row_costTemplate).Hidden = True

End Sub

Private Sub AddArmEffort(wkb As Workbook)

    Dim wsSummary As Worksheet
    Dim wsArm As Worksheet
    Dim wsSalaries As Worksheet
    Dim armNameRng As Range
    
    Dim gridSummary As New clsGridBudgetSummary
    Dim gridArm As New clsGrid
    Dim gridSalaries As New clsGridSalaryCalcs

    Dim hoursRng1 As String
    Dim hoursRng2 As String
    Dim hoursRng3 As String
    Dim hoursRng4 As String
    Dim hoursRng5 As String
    Dim hoursRng6 As String
    Dim hoursRng7 As String
    Dim hoursRng8 As String
    Dim hoursRng9 As String
    
    Dim durationRng As String

    gridSalaries.MapSheet wkb.Worksheets(salaryCalcsName)
    
    With gridSalaries.ws
        hoursRng1 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 0).Address(external:=True)
        hoursRng2 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 1).Address(external:=True)
        hoursRng3 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 2).Address(external:=True)
        hoursRng4 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 3).Address(external:=True)
        hoursRng5 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 4).Address(external:=True)
        hoursRng6 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 5).Address(external:=True)
        hoursRng7 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 6).Address(external:=True)
        hoursRng8 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 7).Address(external:=True)
        hoursRng9 = .Cells(gridSalaries.row_billableHours, gridSalaries.column_firstTitle + 8).Address(external:=True)
    End With
    
    Dim i As Integer
    
    Dim currRow As Integer

    gridSummary.MapSheet wkb
    
    Set wsSummary = wkb.Worksheets(budgetSummaryName)
    'unhide template row
    wsSummary.Rows(gridSummary.row_effortTemplate).Resize(9).Hidden = False
    
    i = 0
    For Each wsArm In wkb.Worksheets
        If LCase(Left(wsArm.name, 4)) = "arm_" And Not LCase(Left(wsArm.name, 12)) = "arm_template" Then
            gridArm.MapSheet wsArm
            gridSummary.MapSheet wkb
            i = i + 1
            If i = 1 Then
                currRow = gridSummary.row_firstEffort + 1
            Else
                With wsSummary
                    With .Rows(gridSummary.row_effortTemplate).Resize(9)
                        .Copy
                        .Insert Shift:=xlDown
                        ' Clear the clipboard march ants line
                        Application.CutCopyMode = False
                    End With
                    
                    currRow = gridSummary.row_effortTemplate
                    
                    'clear label
                    .Cells(currRow, 1).Clear
                End With
            End If
            
            durationRng = wsSummary.Cells(currRow, gridSummary.column_effort).Offset(0, -1).Address(external:=True)
            
            With gridArm.ws
                Set armNameRng = .Cells(gridArm.row_armName, gridArm.column_onCoreProcedures)
                wsSummary.Cells(currRow, gridSummary.column_armName).Formula2 = mdlFormulas.BuildBdgtSummArmNameFormula(armNameRng)
                                         
                wsSummary.Cells(currRow + 0, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 0, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng1 & "/" & durationRng
                
                wsSummary.Cells(currRow + 1, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 1, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng2 & "/" & durationRng
                
                wsSummary.Cells(currRow + 2, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 2, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng3 & "/" & durationRng
                
                wsSummary.Cells(currRow + 3, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 3, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng4 & "/" & durationRng
                
                wsSummary.Cells(currRow + 4, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 4, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng5 & "/" & durationRng
                
                wsSummary.Cells(currRow + 5, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 5, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng6 & "/" & durationRng
                
                wsSummary.Cells(currRow + 6, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 6, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng7 & "/" & durationRng
                
                wsSummary.Cells(currRow + 7, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 7, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng8 & "/" & durationRng
                
                wsSummary.Cells(currRow + 8, gridSummary.column_effort).Formula2 = "=" & _
                        .Cells(gridArm.row_firstTotalEffort + 8, gridArm.column_horizontalTotals).Address(external:=True) & _
                        "/" & hoursRng9 & "/" & durationRng
               
            End With
        End If
    Next wsArm
    
    gridSummary.MapSheet wkb
    
    ' hide template rows
    wsSummary.Rows(gridSummary.row_effortTemplate).Resize(9).Hidden = True

    ' hide rows that are disabled on Salary Calculations sheet
    For i = 0 To 8
        If mdlSalaryCalcs.IsTitleEnabled(wkb, i) = False Then
            mdlSalaryCalcs.HideTitleOnBudgetSummary wkb, i, True
        End If
    Next i

    
End Sub


'this function writes BUDGET summary of an arm to a table on a destination sheet
Private Sub get_arm_budget_summary(wkb As Workbook, _
                                    destination_sheet_name As String, _
                                    arm_sheet_name As String, _
                                    destination_sheet_cur_row As Integer, _
                                    arm_name_row As Integer, _
                                    arm_name_col As Integer, _
                                    source_totals_first_row, _
                                    source_grand_arm_totals_column As Integer, _
                                    source_bch_portion_arm_totals_column As Integer)

    Dim destination_first_column As Integer
    destination_first_column = 2
    
    Dim destination_number_of_participants_column As Integer
    destination_number_of_participants_column = 9
    
    Dim destination_number_of_participants_cell As String
    destination_number_of_participants_cell = wkb.Sheets(destination_sheet_name).Cells(destination_sheet_cur_row, destination_number_of_participants_column).Address(False, False)

    With wkb.Sheets(destination_sheet_name)
    
        'add arm name
        .Cells(destination_sheet_cur_row, destination_first_column).formula = "=concat(" & Chr(34) & Right(arm_sheet_name, Len(arm_sheet_name) - 15) & Chr(34) & "," & Chr(34) & " - " & Chr(34) & ", " _
                                                                            & wkb.Sheets(arm_sheet_name).Cells(arm_name_row, arm_name_col).Address(external:=True) & ")"
        
        'pull per patient costs from arm
        .Cells(destination_sheet_cur_row, destination_first_column + 1).formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row, source_grand_arm_totals_column).Address(external:=True)
        .Cells(destination_sheet_cur_row, destination_first_column + 2).formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 1, source_grand_arm_totals_column).Address(external:=True)
        
        .Cells(destination_sheet_cur_row, destination_first_column + 3).formula = "=" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 1).Address(RowAbsolute:=False, columnabsolute:=False) _
                                                                & "+" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 2).Address(RowAbsolute:=False, columnabsolute:=False)
        
        .Cells(destination_sheet_cur_row, destination_first_column + 4).formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 3, source_grand_arm_totals_column).Address(external:=True)
        .Cells(destination_sheet_cur_row, destination_first_column + 5).formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 4, source_grand_arm_totals_column).Address(external:=True)
        
        .Cells(destination_sheet_cur_row, destination_first_column + 6).formula = "=" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 3).Address(RowAbsolute:=False, columnabsolute:=False) _
                                                                & "+" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 4).Address(RowAbsolute:=False, columnabsolute:=False) _
                                                                & "+" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 5).Address(RowAbsolute:=False, columnabsolute:=False)
            
        'pull BCH OAK costs from arm
        .Cells(destination_sheet_cur_row, destination_first_column + 14).formula = "=" _
                                                                & "SUM(" _
                                                                & wkb.Sheets(arm_sheet_name).Range(wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row, source_bch_portion_arm_totals_column), _
                                                                                                    wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 1, source_bch_portion_arm_totals_column)).Address(external:=True) _
                                                                & ")*" & destination_number_of_participants_cell
        
        
        .Cells(destination_sheet_cur_row, destination_first_column + 15).formula = "=" _
                                                                & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 3, source_bch_portion_arm_totals_column).Address(external:=True) _
                                                                & " * " & destination_number_of_participants_cell
                                                                
        .Cells(destination_sheet_cur_row, destination_first_column + 16).formula = "=" _
                                                                & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 4, source_bch_portion_arm_totals_column).Address(external:=True) _
                                                                & " * " & destination_number_of_participants_cell
                                                                
        .Cells(destination_sheet_cur_row, destination_first_column + 17).formula = "=" _
                                                                & "sum(" & Cells(destination_sheet_cur_row, destination_first_column + 14).Address(RowAbsolute:=False, columnabsolute:=False) _
                                                                & ":" & Cells(destination_sheet_cur_row, destination_first_column + 16).Address(RowAbsolute:=False, columnabsolute:=False) & ")"

    End With
End Sub

'this function writes EFFORT summary of an arm to a table on a destination sheet
'Chr(34) - "
Private Sub get_arm_effort_summary(wkb As Workbook, _
                                    destination_sheet_name As String, _
                                    arm_sheet_name As String, _
                                    destination_sheet_cur_row As Integer, _
                                    arm_name_row As Integer, _
                                    arm_first_total_effort_row As Integer, _
                                    arm_first_total_effort_col As Integer, _
                                    first_inflated_rate_row As Integer, _
                                    inflated_rate_col As Integer)

    With wkb.Worksheets(destination_sheet_name)
    
        'add arm name
        .Cells(destination_sheet_cur_row, 2).formula = "=" & Cells(arm_name_row, 2).Address(RowAbsolute:=True, columnabsolute:=True)
                
        'add roles and rates
        '=CONCAT("Total PI Effort, hours | ", DOLLAR('Arm_Template'!$AJ$22),"/hr")
        '=CONCAT("Total CRC Effort, hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
        '=CONCAT("of Total CRC Effort Directly Budgeted, hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
        '=CONCAT("of Total CRC Effort Indirectly Budgeted (Budget Surplus/Deficit), hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
        '=CONCAT("Total NP/Research Nurse Effort, hours | ", DOLLAR('Arm_Template'!$AJ$24),"/hr")
        '=CONCAT("Total PPM Effort, hours, | ", DOLLAR('Arm_Template'!$AJ$25),"/hr")
        '=CONCAT("Total Lead CRC Effort, hours | ", DOLLAR('Arm_Template'!$AJ$26),"/hr")
        '=CONCAT("Total Post Award Effort, hours | ", DOLLAR('Arm_Template'!$AJ$27),"/hr")
        
        .Cells(destination_sheet_cur_row + 1, 2).formula = "=CONCAT(" & Chr(34) & "Total PI Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
        
        .Cells(destination_sheet_cur_row + 2, 2).formula = "=CONCAT(" & Chr(34) & "Total CRC Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
        
        .Cells(destination_sheet_cur_row + 3, 2).formula = "=CONCAT(" & Chr(34) & "of Total CRC Effort Directly Budgeted, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
        
        .Cells(destination_sheet_cur_row + 4, 2).formula = "=CONCAT(" & Chr(34) & "of Total CRC Effort Indirectly Budgeted (Budget Surplus/Deficit), hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 5, 2).formula = "=CONCAT(" & Chr(34) & "Total NP/Research Nurse Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 2, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 6, 2).formula = "=CONCAT(" & Chr(34) & "Total PPM Effort, hours, | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 3, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 7, 2).formula = "=CONCAT(" & Chr(34) & "Total Lead CRC Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 4, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 8, 2).formula = "=CONCAT(" & Chr(34) & "Total Post Award Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 5, inflated_rate_col).Address(RowAbsolute:=True, columnabsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        
        'pull Study Team's effort from arm sheet - effort per arm per patient
        .Cells(destination_sheet_cur_row + 1, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 2, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 1, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 3, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 2, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 4, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 3, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 5, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 4, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 6, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 5, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 7, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 6, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 8, 3).formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 7, arm_first_total_effort_col).Address(RowAbsolute:=True, columnabsolute:=False)
        
        'link number of patients for arm to number of patients listed in the "per arm budget summary" section
        .Cells(destination_sheet_cur_row + 1, 4).formula = "=" & Cells(arm_name_row, 9).Address(RowAbsolute:=True, columnabsolute:=True)
        
        'calculate total Study Team's effort for arm - effort per arm for all patients
        .Cells(destination_sheet_cur_row + 1, 5).formula = "=" & Cells(destination_sheet_cur_row + 1, 4).Address & "*" & Cells(destination_sheet_cur_row + 1, 3).Address(RowAbsolute:=False, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 1, 5).Copy
        .Range(.Cells(destination_sheet_cur_row + 2, 5), .Cells(destination_sheet_cur_row + 8, 5)).PasteSpecial xlPasteFormulas
        Application.CutCopyMode = False 'Clears Excel Cut/Copy

        'calculate total Study Team's effort for arm - effort per arm for all patients
        .Cells(destination_sheet_cur_row + 1, 8).formula = "=" & Cells(destination_sheet_cur_row + 1, 7).Address & "*" & Cells(destination_sheet_cur_row + 1, 6).Address(RowAbsolute:=False, columnabsolute:=False)
        .Cells(destination_sheet_cur_row + 1, 8).Copy
        .Range(.Cells(destination_sheet_cur_row + 2, 8), .Cells(destination_sheet_cur_row + 8, 8)).PasteSpecial xlPasteFormulas
        Application.CutCopyMode = False 'Clears Excel Cut/Copy
    End With
End Sub


