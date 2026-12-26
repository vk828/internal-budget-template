Attribute VB_Name = "mdlDriver"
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

Sub AddAuditFormula(wsDriver As Worksheet)

    Call mdlDependent.AddAuditFormula(wsDriver, wsDriver)

End Sub

Sub AddArmName(ws As Worksheet, armName As String)

    Dim grid As New clsGrid
    grid.MapSheet ws
    
    ws.Cells(grid.row_armName, grid.column_onCoreProcedures).value = armName

End Sub

Sub UpdateArmNameDependentAndDriver(wsDriver As Worksheet, Optional armName As String = "default")
    
    Dim msg As String
    Dim position As Integer
    Dim grid As New clsGrid
    grid.MapSheet wsDriver
    
    ' If the name is already in the cell, get this name
    If armName = "default" Then
        armName = wsDriver.Cells(grid.row_armName, grid.column_onCoreProcedures).value
        position = InStr(1, armName, Chr(10))
        
        If position > 0 Then armName = Left(armName, position - 1)
    End If
    
    msg = armName & Chr(10) & "Dependent: No | Driver: Self"

    ' Find the position of the first line break (Chr(10))
    position = InStr(1, msg, Chr(10))
    
    With wsDriver.Cells(grid.row_armName, grid.column_onCoreProcedures)
        .value = msg
        .Font.Bold = True
        .WrapText = False   'OCTA requested not to wraptext
        ' Unbold everything from the character right after Chr(10) to the end
        .Characters(Start:=position + 1).Font.Bold = False
    End With
End Sub

Sub MakeSheetDriver(wsDriver As Worksheet)
'copy/paste values in sectionOne, sectionTwo, sectionThree and update AuditFormula

    Dim grid As New clsGrid
    grid.MapSheet wsDriver
    Dim i As Integer

    ' in case a user removes the 'first visit' column label
    If grid.column_firstVisit = 0 Then grid.column_firstVisit = grid.column_budgetRate + 1

    Call UpdateArmNameDependentAndDriver(wsDriver)

    With wsDriver
        'section one
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_chargemaster), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_sponsorProcedures), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_intrBdgtComments), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_cptCode), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_procedureId), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_piEffort), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_crcEffort), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_nurseEffort), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_sponsorRate), grid)
        Call OverwriteSectionOne(.Cells(grid.row_firstProcedure, grid.column_onCoreComments), grid)
        
        'section two
        Call mdlFormulas.OverwriteFormulas(.Range( _
                                .Cells(grid.row_firstAdminEffort, grid.column_sponsorProcedures), _
                                .Cells(grid.row_lastAdminEffort, grid.column_sponsorProcedures)))
        Call mdlFormulas.OverwriteFormulas(.Cells(grid.row_sponsorTotals, grid.column_sponsorProcedures))
        Call mdlFormulas.OverwriteFormulas(.Range( _
                                .Cells(grid.row_firstAdminEffort, grid.column_intrBdgtComments), _
                                .Cells(grid.row_lastAdminEffort, grid.column_intrBdgtComments)))
        For i = 0 To 8
            Call mdlFormulas.OverwriteFormulas(.Cells(grid.row_firstAdminEffort + 1 + i * 2, grid.column_sponsorRate))
        Next i
        
        'section three
        For i = 0 To 8
            Call OverwriteSectionThree(.Cells(grid.row_firstAdminEffort + 2 * i, grid.column_firstVisit), grid)
'            Call OverwriteSectionThree(.Cells(grid.row_firstAdminEffort + 1 + 2 * i, grid.column_firstVisit), grid)
        Next i
        
    End With
        
    'update formula
    Call AddAuditFormula(wsDriver)

End Sub

Private Sub OverwriteSectionOne(curRng As Range, grid As clsGrid)
    
    With curRng.Parent
        Call mdlFormulas.OverwriteFormulas(.Range(curRng, .Cells(grid.row_lastOncoreProcedurePlus1 - 1, curRng.column)))
        Call mdlFormulas.OverwriteFormulas(.Range(.Cells(grid.row_lastOncoreProcedurePlus1 + 1, curRng.column), _
                                            .Cells(grid.row_lastProcedurePlus1 - 1, curRng.column)))
    End With

End Sub

Private Sub OverwriteSectionThree(curRng As Range, grid As clsGrid)
    
    With curRng.Parent
        Call mdlFormulas.OverwriteFormulas(.Range(curRng, .Cells(curRng.row, grid.column_lastVisitPlus1 - 1)))
    End With

End Sub


