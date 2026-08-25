Attribute VB_Name = "mdlButtons"
Public Sub CPTCodeCheckMacro()

Dim grid As New clsGrid
grid.MapSheet ActiveSheet

Dim btn As Shape
Set btn = ActiveSheet.Shapes(Application.Caller)

With ActiveSheet
    If btn.TextFrame.Characters.Text = "Hide CPT Code Check" Then
        btn.TextFrame.Characters.Text = "Show CPT Code Check"
        .Range(.Cells(1, 1), .Cells(1, 4)).EntireColumn.Hidden = True                        '**Note hard coded column #s!
    Else
        btn.TextFrame.Characters.Text = "Hide CPT Code Check"
        .Range(.Cells(1, 1), .Cells(1, 4)).EntireColumn.Hidden = False                       '**Note hard coded column #s!
    End If
End With

End Sub

Public Sub EffortBasedCostsMacro()

Dim grid As New clsGrid
grid.MapSheet ActiveSheet

Dim btn As Shape
Set btn = ActiveSheet.Shapes(Application.Caller)

With ActiveSheet
    If btn.TextFrame.Characters.Text = "Hide Effort Based Costs" Then
        btn.TextFrame.Characters.Text = "Show Effort Based Costs"
        .Range(.Cells(1, grid.column_piEffort), .Cells(1, grid.column_nurseEffort)).EntireColumn.Hidden = True
        .Range(.Cells(grid.row_beginEffortSubtotals, 1), .Cells(grid.row_endEffortSubtotals, 1)).EntireColumn.Hidden = True
    Else
        btn.TextFrame.Characters.Text = "Hide Effort Based Costs"
        .Range(.Cells(1, grid.column_piEffort), .Cells(1, grid.column_nurseEffort)).EntireColumn.Hidden = False
        .Range(.Cells(grid.row_beginEffortSubtotals, 1), .Cells(grid.row_endEffortSubtotals, 1)).EntireColumn.Hidden = False
    End If
End With

End Sub

Public Sub StudyTeamViewMacro()

Dim grid As New clsGrid
grid.MapSheet ActiveSheet

Dim btn As Shape
Set btn = ActiveSheet.Shapes(Application.Caller)
      
With ActiveSheet
    If btn.TextFrame.Characters.Text = "Study Team View On" Then
        btn.TextFrame.Characters.Text = "Unhide All"

' [VK 25Aug26] Shape names are different on each arm. This code doesn't work; I commented it out
'        If .Name <> "Invoices_Procedures" Then
'            .Shapes("Rectangle 8").TextFrame.Characters.Text = "Show Sponsor Labels"
'            .Shapes("Rectangle 16").TextFrame.Characters.Text = "Show Effort Based Costs"
'            .Shapes("Rectangle 17").TextFrame.Characters.Text = "Show CPT Code Check"
'        End If
                
        ' 0. Hide Label column and row
        .Cells(1, 1).EntireColumn.Hidden = True
        .Cells(1, 1).EntireRow.Hidden = True
        
        ' 1. Hide COLUMNs: from second through Chargemaster + 2
        .Range(.Cells(1, 2), .Cells(1, grid.column_chargemaster + 2)).EntireColumn.Hidden = True
        
        ' 2. Hide COLUMN: Sponsor Procedures for 'Arm_...' sheets and Oncore Procedures for 'Invoices_Procedures' sheet
        If .Name <> "Invoices_Procedures" Then
            .Cells(1, grid.column_sponsorProcedures).EntireColumn.Hidden = True
        Else
            .Cells(1, grid.column_onCoreProcedures).EntireColumn.Hidden = True
        End If
        
        ' 3. Hide COLUMNs: from Int Bdgt Comments + 1 through Budget Rate - 1
        .Range(.Cells(1, grid.column_intrBdgtComments + 1), .Cells(1, grid.column_budgetRate - 1)).EntireColumn.Hidden = True
                
        If .Name <> "Invoices_Procedures" Then
            ' 4. Hide ROW: Sponsor Visits
            .Cells(grid.row_sponsorVisits, 1).EntireRow.Hidden = True

            ' 5. Hide ROWs: from Sponsor Totals - 2 through Estimated Total Cost
            .Range(.Cells(grid.row_sponsorTotals - 2, 1), .Cells(grid.row_estimatedTotalCost, 1)).EntireRow.Hidden = True
        End If
    Else
        btn.TextFrame.Characters.Text = "Study Team View On"
        
        '1. Unhide COLUMNs: from second through Chargemaster + 2
        .Range(.Cells(1, 2), .Cells(1, grid.column_chargemaster + 2)).EntireColumn.Hidden = False

        ' 2. Unhide COLUMN: Sponsor Procedures for 'Arm_...' sheets and Oncore Procedures for 'Invoices_Procedures' sheet
        If .Name <> "Invoices_Procedures" Then
            .Cells(1, grid.column_sponsorProcedures).EntireColumn.Hidden = False
        Else
            .Cells(1, grid.column_onCoreProcedures).EntireColumn.Hidden = False
        End If
        
        ' 3. Unhide COLUMNs: from Int Bdgt Comments + 1 through Budget Rate - 1
        .Range(.Cells(1, grid.column_intrBdgtComments + 1), .Cells(1, grid.column_budgetRate - 1)).EntireColumn.Hidden = False
        
        
        If .Name <> "Invoices_Procedures" Then
            ' 4. Unhide ROW: Sponsor Visits
            .Cells(grid.row_sponsorVisits, 1).EntireRow.Hidden = False
        
            ' 5. Unhide ROWs: from Sponsor Totals - 2 through Estimated Total Cost
            .Range(.Cells(grid.row_sponsorTotals - 2, 1), .Cells(grid.row_estimatedTotalCost, 1)).EntireRow.Hidden = False
        End If
    End If
End With

End Sub

Public Sub SponsorLabelsMacro()

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(Application.Caller)
    
    With ActiveSheet
       If btn.TextFrame.Characters.Text = "Hide Sponsor Labels" Then
            btn.TextFrame.Characters.Text = "Show Sponsor Labels"
            .Cells(1, grid.column_sponsorProcedures).EntireColumn.Hidden = True
            .Cells(grid.row_sponsorVisits, 1).EntireRow.Hidden = True
        Else
            btn.TextFrame.Characters.Text = "Hide Sponsor Labels"
            .Cells(1, grid.column_sponsorProcedures).EntireColumn.Hidden = False
            .Cells(grid.row_sponsorVisits, 1).EntireRow.Hidden = False
        End If
    End With
End Sub

Public Sub UpdateCoverageMacro()
    Dim i                           As Integer
    Dim OnCoreProcedure_Col         As Integer
    Dim FirstOnCoreProcedure_Row    As Integer
    Dim LastOnCoreProcedure_Row     As Integer
    Dim SheetNum                    As Integer
    Dim ProcedureCount              As Integer
    Dim Procedure_Row               As Integer
    Dim Coverage_Col                As Integer
    
    Dim BillingGridFile             As String
    Dim armName                     As String
    Dim OnCoreProcedures(200)       As String
    Dim CoverageComments(200)       As String
    Dim ArmNameWithNoSpaces         As String
    
    Dim wbInternalBudget            As Workbook
    Dim wbBillingGrid               As Workbook
    
    Dim grid                        As New clsGrid
    grid.MapSheet ActiveSheet
    
    'Create array of OnCore procedure names
    OnCoreProcedure_Col = grid.column_onCoreProcedures
    FirstOnCoreProcedure_Row = WorksheetFunction.Match("Procedures in OnCore Calendar", ActiveSheet.Columns(OnCoreProcedure_Col), 0) + 3
    LastOnCoreProcedure_Row = WorksheetFunction.Match("Procedures NOT in OnCore Calendar", ActiveSheet.Columns(OnCoreProcedure_Col), 0) - 1
    ProcedureCount = LastOnCoreProcedure_Row - FirstOnCoreProcedure_Row + 1
    For i = 1 To ProcedureCount
        OnCoreProcedures(i) = Cells(FirstOnCoreProcedure_Row + i - 1, OnCoreProcedure_Col).Value
    Next

    'Create array of updated coverage comments
    armName = Replace(ActiveSheet.Name, "Arm_", "")
    SheetNum = ActiveSheet.Index
    Set wbInternalBudget = ActiveWorkbook
    BillingGridFile = Application.GetOpenFilename("Excel-files,*.xls*", 1, "Select the updated billing grid", "Open", False)
    Workbooks.Open BillingGridFile
    Set wbBillingGrid = ActiveWorkbook
    For i = 1 To Sheets.Count
        ArmNameWithNoSpaces = Replace(Sheets(i).Name, " ", "_")
        If Right(ArmNameWithNoSpaces, Len(Sheets(i).Name) - 2) = armName Then
            BillingGridSheet = i
        End If
    Next
    Coverage_Col = WorksheetFunction.Match("Comments", ActiveSheet.Rows(2), 0)
    For i = 1 To ProcedureCount
        Procedure_Row = Application.Evaluate("MATCH(""" & OnCoreProcedures(i) & """, trim(" & ActiveSheet.Columns(1).Address & "), 0)")
        CoverageComments(i) = Cells(Procedure_Row, Coverage_Col).Value
    Next
    'Add code to close billing grid?
    
    'Write updated coverage comments into internal budget
    wbInternalBudget.Sheets(SheetNum).Activate
    Coverage_Col = grid.column_onCoreComments
    For i = 1 To ProcedureCount
        Cells(grid.row_firstProcedure + i - 1, Coverage_Col).Value = CoverageComments(i)
    Next
    
End Sub

Public Sub MakeArmDriver()
        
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
        'turn off screen updating and autocalculation
        Application.ScreenUpdating = False
        Application.Calculation = xlManual
        
        Call mdlDriver.MakeSheetDriver(ActiveSheet)
        
        'turn on screen updating and autocalculation
        Application.ScreenUpdating = True
        Application.Calculation = xlAutomatic
        
        MsgBox "You chose Yes. '" & ActiveSheet.Name & "' sheet is now a driver!"
    Else
        ' What to do if they click No
        MsgBox "You chose No. The macro is stopped."
    End If
End Sub

Public Sub MakeArmDependent()
    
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
            'turn off screen updating and autocalculation
            Application.ScreenUpdating = False
            Application.Calculation = xlManual
            
            Call mdlDependent.MakeSheetDependent(wsDependent.Parent.Sheets(driverSheetName), wsDependent)
            Unload frmSelectDriver
            
            'turn on screen updating and autocalculation
            Application.ScreenUpdating = True
            Application.Calculation = xlAutomatic
            
            'return view back to dependent sheet
            wsDependent.Activate
            
            MsgBox "You chose Yes. '" & wsDependent.Name & "' sheet is now a dependent of '" & driverSheetName & "' sheet!"
        Else
            ' If user hit Exit or X on the UserForm
            Unload frmSelectDriver
            
            'return view back to dependent sheet
            wsDependent.Activate
            
            MsgBox "Selection cancelled. No changes were made.", vbExclamation
        End If
        
    Else
        ' What to do if they click No
        MsgBox "You chose No. The macro is stopped."
    End If
    
End Sub

Public Sub TotalEffortViewMacro()

    Dim grid As New clsGrid
    grid.MapSheet ActiveSheet
    
    Dim btn As Shape
    Set btn = ActiveSheet.Shapes(Application.Caller)
    
    Dim i As Integer
          
    With ActiveSheet
        If btn.TextFrame.Characters.Text = "Hide Total Effort" Then
            btn.TextFrame.Characters.Text = "Show Total Effort"
            .Rows((grid.row_firstTotalEffort - 1) & ":" & grid.row_lastTotalEffort).Hidden = True
        Else
            btn.TextFrame.Characters.Text = "Hide Total Effort"
            .Rows(grid.row_firstTotalEffort - 1).Hidden = False
            
            For i = 0 To 8
            
                If mdlSalaryCalcs.IsTitleEnabled(i) = 1 Then .Rows(grid.row_firstTotalEffort + i).Hidden = False
                
            Next i
            
        End If
    End With

End Sub

Public Sub UpdateCalendar()
'this is Tool2
End Sub

Public Sub ImportNewArm()
'this will import a new arm
End Sub
