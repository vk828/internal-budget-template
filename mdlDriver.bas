Attribute VB_Name = "mdlDriver"
Option Explicit

Sub AddAuditFormula(wsDriver As Worksheet)

    Call mdlDependent.AddAuditFormula(wsDriver, wsDriver)

End Sub

Sub MakeSheetDriver(wsDriver As Worksheet)
'copy/paste values in sectionOne, sectionTwo, sectionThree and update AuditFormula

    Dim grid As New clsGrid
    grid.MapSheet wsDriver
    Dim i As Integer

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
        For i = 0 To 5
            Call mdlFormulas.OverwriteFormulas(.Cells(grid.row_firstAdminEffort + 2 + i * 3, grid.column_sponsorRate))
        Next i
        
        'section three
        For i = 0 To 5
            Call OverwriteSectionThree(.Cells(grid.row_firstAdminEffort + 3 * i, grid.column_firstVisit), grid)
            Call OverwriteSectionThree(.Cells(grid.row_firstAdminEffort + 2 + 3 * i, grid.column_firstVisit), grid)
        Next i
        
    End With
        
    'update formula
    Call AddAuditFormula(wsDriver)

End Sub

Private Sub OverwriteSectionOne(curRng As Range, grid As clsGrid)
    
    With curRng.Parent
        Call mdlFormulas.OverwriteFormulas(.Range(curRng, .Cells(grid.row_lastOncoreProcedure, curRng.Column)))
        Call mdlFormulas.OverwriteFormulas(.Range(.Cells(grid.row_lastOncoreProcedure + 2, curRng.Column), _
                                            .Cells(grid.row_lastProcedure, curRng.Column)))
    End With

End Sub

Private Sub OverwriteSectionThree(curRng As Range, grid As clsGrid)
    
    With curRng.Parent
        Call mdlFormulas.OverwriteFormulas(.Range(curRng, .Cells(curRng.Row, grid.column_lastVisit)))
    End With

End Sub
