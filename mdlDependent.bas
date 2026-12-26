Attribute VB_Name = "mdlDependent"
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

Sub MakeSheetDependent(wsDriver As Worksheet, wsDependent As Worksheet)

    Call UpdateArmNameDependentAndDriver(wsDependent, wsDriver.name)
    Call AddLookupsSectionOne(wsDriver, wsDependent)
    Call AddLookupsSectionTwo(wsDriver, wsDependent)
    Call AddLookupsSectionThree(wsDriver, wsDependent)
    Call AddAuditFormula(wsDriver, wsDependent)
        
End Sub

Sub AddArmName(ws As Worksheet, armName As String)

    Dim grid As New clsGrid
    grid.MapSheet ws
    
    ws.Cells(grid.row_armName, grid.column_onCoreProcedures).value = armName

End Sub

Sub UpdateArmNameDependentAndDriver(wsDependent As Worksheet, driverName As String, Optional armName As String = "default")
    
    Dim msg As String
    Dim position As Integer
    Dim grid As New clsGrid
    grid.MapSheet wsDependent
    
    ' If the name is already in the cell, get this name
    If armName = "default" Then
        armName = wsDependent.Cells(grid.row_armName, grid.column_onCoreProcedures).value
        position = InStr(1, armName, Chr(10))
        
        If position > 0 Then armName = Left(armName, position - 1)
    End If
    
    msg = armName & Chr(10) & "Dependent: Yes | Driver: '" & driverName & "' sheet"

    ' Find the position of the first line break (Chr(10))
    position = InStr(1, msg, Chr(10))
    
    With wsDependent.Cells(grid.row_armName, grid.column_onCoreProcedures)
        .value = msg
        .Font.Bold = True
        .WrapText = False   'OCTA requested not to wraptext
        ' Unbold everything from the character right after Chr(10) to the end
        .Characters(Start:=position + 1).Font.Bold = False
    End With
End Sub

Private Sub AddLookupsSectionOne(wsDriver As Worksheet, wsDependent As Worksheet)

    Dim driverGrid As New clsGrid
    Dim dependentGrid As New clsGrid
    Dim curRng As Range
    Dim curColumn As Integer
    
    driverGrid.MapSheet wsDriver
    dependentGrid.MapSheet wsDependent
    
    Dim blankProcedureOutput_chargemasters As String
    
    Dim defaultOutput_chargemasters As String
    Dim defaultOutput_sponsorProcedures As String
    Dim defaultOutput_comments As String
    Dim defaultOutput_cptCode As String
    Dim defaultOutput_procedureId As String
    Dim defaultOutput_piMins As Variant
    Dim defaultOutput_crcMins As Variant
    Dim defaultOutput_nurseMins As Variant
    Dim defaultOutput_sponsorRate As String
    Dim defaultOutput_oncoreComments As String

    Dim procedureNotFoundOutput_chargemasters As String
    Dim procedureNotFoundOutput_sponsorProcedures As String
    Dim procedureNotFoundOutput_comments As String
    Dim procedureNotFoundOutput_cptCode As String
    Dim procedureNotFoundOutput_procedureId As String
    Dim procedureNotFoundOutput_piMins As String
    Dim procedureNotFoundOutput_crcMins As String
    Dim procedureNotFoundOutput_nurseMins As String
    Dim procedureNotFoundOutput_sponsorRate As String
    Dim procedureNotFoundOutput_oncoreComments As String
    
    Dim grid As New clsGridBudgetSummary
    grid.MapSheet wsDriver.Parent
    
    blankProcedureOutput_chargemasters = grid.rng_dropdown4.Address(external:=True)
    
    defaultOutput_chargemasters = Chr(34) & Chr(34)
    defaultOutput_sponsorProcedures = Chr(34) & Chr(34)
    defaultOutput_comments = Chr(34) & Chr(34)
    defaultOutput_cptCode = Chr(34) & Chr(34)
    defaultOutput_procedureId = Chr(34) & Chr(34)
    defaultOutput_piMins = 0
    defaultOutput_crcMins = 0
    defaultOutput_nurseMins = 0
    defaultOutput_sponsorRate = Chr(34) & Chr(34)
    defaultOutput_oncoreComments = Chr(34) & Chr(34)

    procedureNotFoundOutput_chargemasters = """*input 1 of 6*"""
    procedureNotFoundOutput_sponsorProcedures = """"""
    procedureNotFoundOutput_comments = Chr(34) & "***ATTENTION: procedure NOT found; either change the procedure name to match a procedure shown on the driver arm or" _
                                    & " price this new procedure manually by setting all 6 input fields***" & Chr(34)
    procedureNotFoundOutput_cptCode = """*input 2 of 6*"""
    procedureNotFoundOutput_procedureId = """*input 3 of 6*"""
    procedureNotFoundOutput_piMins = """*input 4 of 6*"""
    procedureNotFoundOutput_crcMins = """*input 5 of 6*"""
    procedureNotFoundOutput_nurseMins = """*input 6 of 6*"""
    procedureNotFoundOutput_sponsorRate = """"""
    procedureNotFoundOutput_oncoreComments = Chr(34) & "***ATTENTION: CA procedure NOT found; make sure procedures in the Official Coverage Analysis" _
                                    & " section on all arms match procedures listed on OnCore Calendar***" & Chr(34)
    
    With wsDependent
            
        'add vlookup logic to one cell and copy/paste it to the appropriate cells

            
        '1. add and copy/paste lookup logic - CHARGEMASTER
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_chargemaster)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_chargemaster, _
                                        blankProcedureOutput_chargemasters, _
                                        defaultOutput_chargemasters, _
                                        procedureNotFoundOutput_chargemasters)
        
        Call CopyPasteSectionOne(curRng, dependentGrid)

        '2. add and copy/paste lookup logic - SPONSOR Procedures
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_sponsorProcedures)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_sponsorProcedures, _
                                        defaultOutput_sponsorProcedures, _
                                        defaultOutput_sponsorProcedures, _
                                        procedureNotFoundOutput_sponsorProcedures)
                                        
        Call CopyPasteSectionOne(curRng, dependentGrid)

        '3. add and copy/paste lookup logic - COMMENTS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_intrBdgtComments)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_intrBdgtComments, _
                                        defaultOutput_comments, _
                                        defaultOutput_comments, _
                                        procedureNotFoundOutput_comments)

        Call CopyPasteSectionOne(curRng, dependentGrid)
        
        '4. add and copy/paste lookup logic - CPT CODE
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_cptCode)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_cptCode, _
                                        defaultOutput_cptCode, _
                                        defaultOutput_cptCode, _
                                        procedureNotFoundOutput_cptCode)
                                        
        Call CopyPasteSectionOne(curRng, dependentGrid)
                                        
        '5. add and copy/paste lookup logic - PROCEDURE_ID/EAP
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_procedureId)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_procedureId, _
                                        defaultOutput_procedureId, _
                                        defaultOutput_procedureId, _
                                        procedureNotFoundOutput_procedureId)

        Call CopyPasteSectionOne(curRng, dependentGrid)

        '6. add and copy/paste lookup logic - PI MINS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_piEffort)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_piEffort, _
                                        defaultOutput_piMins, _
                                        defaultOutput_piMins, _
                                        procedureNotFoundOutput_piMins)
        
        Call CopyPasteSectionOne(curRng, dependentGrid)
        
        '7. add and copy/paste lookup logic - CRC MINS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_crcEffort)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_crcEffort, _
                                        defaultOutput_crcMins, _
                                        defaultOutput_crcMins, _
                                        procedureNotFoundOutput_crcMins)
        
        Call CopyPasteSectionOne(curRng, dependentGrid)
        
        '8. add and copy/paste lookup logic - NURSE MINS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_nurseEffort)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_nurseEffort, _
                                        defaultOutput_nurseMins, _
                                        defaultOutput_nurseMins, _
                                        procedureNotFoundOutput_nurseMins)

        Call CopyPasteSectionOne(curRng, dependentGrid)

        '9. add and copy/paste lookup logic - SPONSOR RATE
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_sponsorRate)

        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_sponsorRate, _
                                        defaultOutput_sponsorRate, _
                                        defaultOutput_sponsorRate, _
                                        procedureNotFoundOutput_sponsorRate)

        Call CopyPasteSectionOne(curRng, dependentGrid)

        '10. add and copy/paste lookup logic - OnCore COMMENTS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_onCoreComments)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_onCoreComments, _
                                        defaultOutput_oncoreComments, _
                                        defaultOutput_oncoreComments, _
                                        procedureNotFoundOutput_oncoreComments)
        
        'oncore comments must not be populated beyond dependentGrid.row_lastOncoreProcedure
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastOncoreProcedurePlus1 - 1, curRng.column)))
        
    End With
End Sub

Private Sub CopyPasteSectionOne(curRng As Range, dependentGrid As clsGrid)
    
    With curRng.Parent
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastOncoreProcedurePlus1 - 1, curRng.column)))
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(.Cells(dependentGrid.row_lastOncoreProcedurePlus1 + 1, curRng.column), _
                                            .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))
    End With

End Sub

Private Sub AddLookupsSectionTwo(wsDriver As Worksheet, wsDependent As Worksheet)

    Dim driverGrid As New clsGrid
    Dim dependentGrid As New clsGrid
    Dim curRng As Range
    Dim curColumn As Integer
    
    driverGrid.MapSheet wsDriver
    dependentGrid.MapSheet wsDependent
    
    Dim defaultOutput As String
    Dim procedureNotFoundOutput As String
    
    defaultOutput = Chr(34) & Chr(34)
    procedureNotFoundOutput = """"""
    
    With wsDependent
            
        'add vlookup logic to one cell and copy/paste it to the appropriate cells

            
        '1. add and copy/paste lookup logic - SPONSOR Procedures
        Set curRng = .Cells(dependentGrid.row_firstAdminEffort, dependentGrid.column_sponsorProcedures)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstAdminEffort, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstAdminEffort, driverGrid.column_onCoreProcedures, driverGrid.row_sponsorTotals, _
                                        driverGrid.column_sponsorProcedures, _
                                        defaultOutput, _
                                        defaultOutput, _
                                        procedureNotFoundOutput)
                                        
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastAdminEffort, curRng.column)))
        Call mdlFormulas.CopyPasteFormulas(curRng, .Cells(dependentGrid.row_sponsorTotals, curRng.column))

        '2. add and copy/paste lookup logic - COMMENTS
        Set curRng = .Cells(dependentGrid.row_firstAdminEffort, dependentGrid.column_intrBdgtComments)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstAdminEffort, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstAdminEffort, driverGrid.column_onCoreProcedures, driverGrid.row_lastAdminEffort, _
                                        driverGrid.column_intrBdgtComments, _
                                        defaultOutput, _
                                        defaultOutput, _
                                        procedureNotFoundOutput)

        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastAdminEffort, curRng.column)))

        '3. add and copy/paste lookup logic - SPONSOR RATE
        Set curRng = .Cells(dependentGrid.row_firstAdminEffort + 1, dependentGrid.column_sponsorRate)

        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.name, _
                                        dependentGrid.row_firstAdminEffort + 1, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstAdminEffort, driverGrid.column_onCoreProcedures, driverGrid.row_lastAdminEffort, _
                                        driverGrid.column_sponsorRate, _
                                        defaultOutput, _
                                        defaultOutput, _
                                        procedureNotFoundOutput)

        Dim i As Integer
        For i = 1 To 8
            Call mdlFormulas.CopyPasteFormulas(curRng, .Cells(curRng.row + i * 2, curRng.column))
        Next i
        
    End With
End Sub

Private Sub AddLookupsSectionThree(wsDriver As Worksheet, wsDependent As Worksheet)

    Dim driverGrid As New clsGrid
    Dim dependentGrid As New clsGrid
    Dim curRng As Range
    Dim curRow As Integer
    Dim i As Integer
    
    Dim defaultOutput_hours As String
    Dim defaultOutput_sponsorRate As String
    
    Dim visitNotFoundOutput_hours As String
    Dim visitNotFoundOutput_sponsorRate As String
    
    driverGrid.MapSheet wsDriver
    dependentGrid.MapSheet wsDependent
    
    ' in case a user removes the 'first visit' column label
    If dependentGrid.column_firstVisit = 0 Then dependentGrid.column_firstVisit = dependentGrid.column_budgetRate + 1
    
    'if visit name is blank or sum of all hours for a title is zero
    defaultOutput_hours = 0
    defaultOutput_sponsorRate = defaultOutput_hours

    'if visit name is not found

    visitNotFoundOutput_hours = """visit NOT found; input manually"""
    visitNotFoundOutput_sponsorRate = """set hours above"""

    For i = 0 To 8

        With wsDependent
        
            Set curRng = .Cells(dependentGrid.row_firstAdminEffort + 2 * i, dependentGrid.column_firstVisit)

            curRng.Formula2 = _
                        mdlFormulas.BuildVisitAnchorFormula(wsDriver, _
                        dependentGrid.row_oncoreVisits, dependentGrid.column_firstVisit, _
                        driverGrid.row_oncoreVisits, driverGrid.column_firstVisit - 1, driverGrid.column_lastVisitPlus1, _
                        driverGrid.row_firstAdminEffort + 2 * i, dependentGrid.row_firstAdminEffort + 2 * i, _
                        defaultOutput_hours, visitNotFoundOutput_hours, _
                        1)
        
            Call mdlFormulas.CopyPasteFormulas(curRng, .Range(.Cells(curRng.row, dependentGrid.column_firstVisit), .Cells(curRng.row, dependentGrid.column_lastVisitPlus1 - 1)))
        
'            Set curRng = .Cells(dependentGrid.row_firstAdminEffort + 1 + 2 * i, dependentGrid.column_firstVisit)
'
'            curRng.Formula2 = _
'                        mdlFormulas.BuildVisitAnchorFormula(wsDriver, _
'                        dependentGrid.row_oncoreVisits, dependentGrid.column_firstVisit, _
'                        driverGrid.row_oncoreVisits, driverGrid.column_firstVisit - 1, driverGrid.column_lastVisitPlus1, _
'                        driverGrid.row_firstAdminEffort + 1 + 2 * i, dependentGrid.row_firstAdminEffort + 1 + 2 * i, _
'                        defaultOutput_sponsorRate, visitNotFoundOutput_sponsorRate, _
'                        3)
'
'            Call mdlFormulas.CopyPasteFormulas(curRng, .Range(.Cells(curRng.row, dependentGrid.column_firstVisit), .Cells(curRng.row, dependentGrid.column_lastVisitPlus1 - 1)))

        
        End With

    Next i


End Sub


Sub AddAuditFormula(wsDriver As Worksheet, wsDependent As Worksheet)

    Dim dependentGrid As New clsGrid
        
    dependentGrid.MapSheet wsDependent
    
    With wsDependent
        .Cells(dependentGrid.row_checkCell, dependentGrid.column_onCoreProcedures).Formula2 = mdlFormulas.BuildAuditFormulaDynamic(wsDriver)
    End With
End Sub


