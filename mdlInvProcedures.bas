Attribute VB_Name = "mdlInvProcedures"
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

Sub MakeSheetDependent(wsDriver As Worksheet)
    
    Dim wsDependent As Worksheet
    Set wsDependent = wsDriver.Parent.Sheets(invProceduresName)
    
    Call AddLookups(wsDriver, wsDependent)
    Call AddDriverName(wsDriver, wsDependent)

End Sub

Private Sub AddLookups(wsDriver As Worksheet, wsDependent As Worksheet)

    Dim driverGrid As New clsGrid
    Dim dependentGrid As New clsGrid
    Dim curRng As Range
    Dim curColumn As Integer
    
    driverGrid.MapSheet wsDriver
    dependentGrid.MapSheet wsDependent
    
    Dim blankProcedureOutput_chargemasters As String
    
    Dim defaultOutput_chargemasters As String
    Dim defaultOutput_comments As String
    Dim defaultOutput_cptCode As String
    Dim defaultOutput_procedureId As String
    Dim defaultOutput_piMins As String
    Dim defaultOutput_crcMins As String
    Dim defaultOutput_nurseMins As String
    Dim defaultOutput_sponsorRate As String
    Dim defaultOutput_oncoreProcedures As String

    Dim procedureNotFoundOutput_chargemasters As String
    Dim procedureNotFoundOutput_comments As String
    Dim procedureNotFoundOutput_cptCode As String
    Dim procedureNotFoundOutput_procedureId As String
    Dim procedureNotFoundOutput_piMins As String
    Dim procedureNotFoundOutput_crcMins As String
    Dim procedureNotFoundOutput_nurseMins As String
    Dim procedureNotFoundOutput_sponsorRate As String
    Dim procedureNotFoundOutput_oncoreProcedures As String
    
    Dim grid As New clsGridBudgetSummary
    grid.MapSheet wsDriver.Parent
    
    blankProcedureOutput_chargemasters = grid.rng_dropdown4.Address(external:=True)
    
    defaultOutput_chargemasters = Chr(34) & Chr(34)
    defaultOutput_comments = Chr(34) & Chr(34)
    defaultOutput_cptCode = Chr(34) & Chr(34)
    defaultOutput_procedureId = Chr(34) & Chr(34)
    defaultOutput_piMins = 0
    defaultOutput_crcMins = 0
    defaultOutput_nurseMins = 0
    defaultOutput_sponsorRate = Chr(34) & Chr(34)
    defaultOutput_oncoreProcedures = Chr(34) & Chr(34)

    procedureNotFoundOutput_chargemasters = """*input 1 of 6*"""

    procedureNotFoundOutput_comments = """***ATTENTION: procedure NOT found; either change the procedure name to match a procedure shown on the driver arm or" _
                                    & " price this new procedure manually by setting all 6 input fields***"""
    procedureNotFoundOutput_cptCode = """*input 2 of 6*"""
    procedureNotFoundOutput_procedureId = """*input 3 of 6*"""
    procedureNotFoundOutput_piMins = """*input 4 of 6*"""
    procedureNotFoundOutput_crcMins = """*input 5 of 6*"""
    procedureNotFoundOutput_nurseMins = """*input 6 of 6*"""
    procedureNotFoundOutput_sponsorRate = """"""
    procedureNotFoundOutput_oncoreProcedures = Chr(34) & Chr(34)
    
    With wsDependent
            
        'add vlookup logic to one cell and copy/paste it to the appropriate cells

            
        '1. add and copy/paste lookup logic - CHARGEMASTER
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_chargemaster)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_chargemaster, _
                                        blankProcedureOutput_chargemasters, _
                                        defaultOutput_chargemasters, _
                                        procedureNotFoundOutput_chargemasters)
        
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))

        '2. add and copy/paste lookup logic - COMMENTS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_intrBdgtComments)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_intrBdgtComments, _
                                        defaultOutput_comments, _
                                        defaultOutput_comments, _
                                        procedureNotFoundOutput_comments)

        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))
        
        '3. add and copy/paste lookup logic - CPT CODE
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_cptCode)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_cptCode, _
                                        defaultOutput_cptCode, _
                                        defaultOutput_cptCode, _
                                        procedureNotFoundOutput_cptCode)
                                        
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))
                                        
        '4. add and copy/paste lookup logic - PROCEDURE_ID/EAP
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_procedureId)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_procedureId, _
                                        defaultOutput_procedureId, _
                                        defaultOutput_procedureId, _
                                        procedureNotFoundOutput_procedureId)

        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))

        '5. add and copy/paste lookup logic - PI MINS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_piEffort)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_piEffort, _
                                        defaultOutput_piMins, _
                                        defaultOutput_piMins, _
                                        procedureNotFoundOutput_piMins)
        
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))
        
        '6. add and copy/paste lookup logic - CRC MINS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_crcEffort)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_crcEffort, _
                                        defaultOutput_crcMins, _
                                        defaultOutput_crcMins, _
                                        procedureNotFoundOutput_crcMins)
        
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))
        
        '7. add and copy/paste lookup logic - NURSE MINS
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_nurseEffort)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_nurseEffort, _
                                        defaultOutput_nurseMins, _
                                        defaultOutput_nurseMins, _
                                        procedureNotFoundOutput_nurseMins)

        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))

        '8. add and copy/paste lookup logic - SPONSOR RATE
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_sponsorRate)

        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_onCoreProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_sponsorRate, _
                                        defaultOutput_sponsorRate, _
                                        defaultOutput_sponsorRate, _
                                        procedureNotFoundOutput_sponsorRate)

        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))
        
        '9. add and copy/paste lookup logic - ONCORE PROCEDURES
        Set curRng = .Cells(dependentGrid.row_firstProcedure, dependentGrid.column_onCoreProcedures)
        
        curRng.Formula2 = mdlFormulas.BuildProcedureAnchorFormula(wsDriver.Name, _
                                        dependentGrid.row_firstProcedure, dependentGrid.column_sponsorProcedures, _
                                        driverGrid.row_firstProcedure - 1, driverGrid.column_sponsorProcedures, driverGrid.row_lastProcedurePlus1, _
                                        driverGrid.column_onCoreProcedures, _
                                        defaultOutput_oncoreProcedures, _
                                        defaultOutput_oncoreProcedures, _
                                        procedureNotFoundOutput_oncoreProcedures)
                                        
        Call mdlFormulas.CopyPasteFormulas(curRng, .Range(curRng, .Cells(dependentGrid.row_lastProcedurePlus1 - 1, curRng.column)))

    End With
End Sub

Private Sub AddDriverName(wsDriver As Worksheet, wsDependent As Worksheet)

    Dim msg As String
    Dim startPos As Integer
    Dim dependentGrid As New clsGrid
    
    dependentGrid.MapSheet wsDependent
    
    msg = "Internal Budget: Protocol Required Procedures" & Chr(10) _
            & "(to import: enter procedure name from '" & wsDriver.Name & "' sheet)"
    
    ' Find the position of the first line break (Chr(10))
    startPos = InStr(1, msg, Chr(10))
    
    With wsDependent.Cells(dependentGrid.row_driver, dependentGrid.column_onCoreProcedures)
        .Value = msg
        .Font.Bold = True
        ' Unbold everything from the character right after Chr(10) to the end
        .Characters(Start:=startPos + 1).Font.Bold = False
    End With

End Sub

