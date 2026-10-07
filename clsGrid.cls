VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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

Public ws As Worksheet

Public column_chargemaster As Integer
Public column_onCoreProcedures As Integer
Public column_sponsorProcedures As Integer
Public column_intrBdgtComments As Integer
Public column_cptCode As Integer
Public column_procedureId As Integer
Public column_piEffort As Integer
Public column_crcEffort As Integer
Public column_nurseEffort As Integer
Public column_sponsorRate As Integer
Public column_budgetRate As Integer
Public column_firstVisit As Integer
Public column_lastVisitPlus1 As Integer
Public column_horizontalTotals As Integer
Public column_onCoreComments As Integer
Public column_advancedButtons As Integer
Public column_filterText As Integer

Public row_armName As Integer
Public row_oncoreSegments As Integer
Public row_oncoreVisits As Integer
Public row_sponsorVisits As Integer
Public row_firstProcedure As Integer
Public row_lastOncoreProcedurePlus1 As Integer
Public row_lastProcedurePlus1 As Integer
Public row_firstAdminEffort As Integer
Public row_lastAdminEffort As Integer
Public row_firstTotalEffort As Integer
Public row_lastTotalEffort As Integer
Public row_intrBdgtTotals As Integer
Public row_sponsorTotals As Integer
Public row_variance As Integer
Public row_checkCell As Integer
Public row_beginEffortSubtotals As Integer
Public row_endEffortSubtotals As Integer
Public row_driver As Integer
Public row_estimatedTotalCost As Integer
Public row_scratchPadTop As Integer
Public row_scratchPadBottomPlus1 As Integer

' PUBLIC METHOD: Sets up the worksheet and runs the lookup assignments
Public Sub MapSheet(targetSheet As Worksheet)
    
    Set ws = targetSheet
    
    column_chargemaster = FindColumn(ws, "Chargemaster")
    column_onCoreProcedures = FindColumn(ws, "OnCore Procedures")
    column_sponsorProcedures = FindColumn(ws, "Sponsor Procedures")
    column_intrBdgtComments = FindColumn(ws, "Intr Bdgt Comments")
    column_cptCode = FindColumn(ws, "CPT Code")
    column_procedureId = FindColumn(ws, "Procedure ID")
    column_piEffort = FindColumn(ws, "PI Effort")
    column_crcEffort = FindColumn(ws, "CRC Effort")
    column_nurseEffort = FindColumn(ws, "Nurse Effort")
    column_sponsorRate = FindColumn(ws, "Sponsor Rate")
    column_budgetRate = FindColumn(ws, "Budget Rate")                                  'changed from "Cost" on 26Jul26
    column_firstVisit = FindColumn(ws, "First Visit")
    column_lastVisitPlus1 = FindColumn(ws, "Last Visit Plus1")                   'changed from "Last Visit" on 20Jul26
    column_horizontalTotals = FindColumn(ws, "Row Totals")
    column_onCoreComments = FindColumn(ws, "OnCore Comments")
    column_advancedButtons = FindColumn(ws, "Advanced Buttons")
    column_filterText = FindColumn(ws, "Filter Text")
    
    row_armName = FindRow(ws, "Arm Name")
    row_oncoreSegments = FindRow(ws, "OnCore Segments")
    row_oncoreVisits = FindRow(ws, "OnCore Visits")
    row_sponsorVisits = FindRow(ws, "Sponsor Visits")
    row_firstProcedure = FindRow(ws, "First Procedure")
    row_lastOncoreProcedurePlus1 = FindRow(ws, "Last OnCore Procedure Plus1")    'changed from "Last OnCore Procedure" on 20Jul26
    row_lastProcedurePlus1 = FindRow(ws, "Last Procedure Plus1")                 'changed from "Last Procedure" on 20Jul26
    row_firstAdminEffort = FindRow(ws, "First Admin Effort")
    row_lastAdminEffort = FindRow(ws, "Last Admin Effort")
    row_firstTotalEffort = FindRow(ws, "First Total Effort")
    row_lastTotalEffort = FindRow(ws, "Last Total Effort")
    row_intrBdgtTotals = FindRow(ws, "Intr Bdgt Totals")
    row_sponsorTotals = FindRow(ws, "Sponsor Totals")
    row_variance = FindRow(ws, "Variance")
    row_checkCell = FindRow(ws, "Check")
    row_beginEffortSubtotals = FindRow(ws, "Begin Effort Subtotals")
    row_endEffortSubtotals = FindRow(ws, "End Effort Subtotals")
    row_driver = FindRow(ws, "Driver")
    row_estimatedTotalCost = FindRow(ws, "Estimated Total Cost")
    row_scratchPadTop = FindRow(ws, "Scratch Pad Top")
    row_scratchPadBottomPlus1 = FindRow(ws, "Scratch Pad Bottom Plus1")
    
End Sub

' PUBLIC METHOD: finds limited columns and rows for autocomment functionality
Public Sub MapSheetForAutoComment(targetSheet As Worksheet)
    
    Set ws = targetSheet
    
    column_sponsorRate = FindColumn(ws, "Sponsor Rate")
    column_budgetRate = FindColumn(ws, "Budget Rate")
    column_chargemaster = FindColumn(ws, "Chargemaster")
    column_cptCode = FindColumn(ws, "CPT Code")
    
    row_firstProcedure = FindRow(ws, "First Procedure")
    row_lastProcedurePlus1 = FindRow(ws, "Last Procedure Plus1")
    
    row_firstAdminEffort = FindRow(ws, "First Admin Effort")
    
End Sub

' PUBLIC METHOD: finds limited columns and rows for autocomment functionality
Public Sub MapSheetForCheck(targetSheet As Worksheet)
    
    Set ws = targetSheet
    
    column_onCoreProcedures = FindColumn(ws, "OnCore Procedures")
    row_checkCell = FindRow(ws, "Check")
    row_firstTotalEffort = FindRow(ws, "First Total Effort")
    
End Sub

Private Function FindRow(ws As Worksheet, target As String) As Integer
    ' Function looks for a target text within the first column from row 1 to row 500
    ' and returns the row number or 0 if not found (works on hidden rows)
    Dim searchRange As Range
    Dim matchResult As Variant
    
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(500, 1))
    
    ' Application.Match bypasses hidden row restrictions entirely
    matchResult = Application.Match(target, searchRange, 0)
    
    ' If match finds nothing, it returns an error value
    If IsError(matchResult) Then
        FindRow = 0
    Else
        FindRow = CInt(matchResult)
    End If
End Function

Private Function FindColumn(ws As Worksheet, target As String) As Integer
    ' Looks for target text within row 1 (columns A to ALL)
    ' Works perfectly even if columns are hidden
    ' Returns column number, or 0 if target is not found
    Dim searchRange As Range
    Dim matchResult As Variant
    
    ' Define the 1,000 column search range across row 1
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(1, 1000))
    
    ' Application.Match bypasses column visibility restrictions
    matchResult = Application.Match(target, searchRange, 0)
    
    ' Assign output: return column index if found, else 0
    If IsError(matchResult) Then
        FindColumn = 0
    Else
        FindColumn = CInt(matchResult)
    End If
End Function

Public Sub CopyFrom(sourceGrid As clsGrid)
    ' Copy the worksheet reference
    Set Me.ws = sourceGrid.ws
    
    ' Copy all column indexes
    Me.column_chargemaster = sourceGrid.column_chargemaster
    Me.column_onCoreProcedures = sourceGrid.column_onCoreProcedures
    Me.column_sponsorProcedures = sourceGrid.column_sponsorProcedures
    Me.column_intrBdgtComments = sourceGrid.column_intrBdgtComments
    Me.column_cptCode = sourceGrid.column_cptCode
    Me.column_procedureId = sourceGrid.column_procedureId
    Me.column_piEffort = sourceGrid.column_piEffort
    Me.column_crcEffort = sourceGrid.column_crcEffort
    Me.column_nurseEffort = sourceGrid.column_nurseEffort
    Me.column_sponsorRate = sourceGrid.column_sponsorRate
    Me.column_budgetRate = sourceGrid.column_budgetRate
    Me.column_firstVisit = sourceGrid.column_firstVisit
    Me.column_lastVisitPlus1 = sourceGrid.column_lastVisitPlus1
    Me.column_horizontalTotals = sourceGrid.column_horizontalTotals
    Me.column_onCoreComments = sourceGrid.column_onCoreComments

    ' Copy all row indexes
    Me.row_armName = sourceGrid.row_armName
    Me.row_oncoreSegments = sourceGrid.row_oncoreSegments
    Me.row_oncoreVisits = sourceGrid.row_oncoreVisits
    Me.row_sponsorVisits = sourceGrid.row_sponsorVisits
    Me.row_firstProcedure = sourceGrid.row_firstProcedure
    Me.row_lastOncoreProcedurePlus1 = sourceGrid.row_lastOncoreProcedurePlus1
    Me.row_lastProcedurePlus1 = sourceGrid.row_lastProcedurePlus1
    Me.row_firstAdminEffort = sourceGrid.row_firstAdminEffort
    Me.row_lastAdminEffort = sourceGrid.row_lastAdminEffort
    Me.row_intrBdgtTotals = sourceGrid.row_intrBdgtTotals
    Me.row_sponsorTotals = sourceGrid.row_sponsorTotals
    Me.row_variance = sourceGrid.row_variance
    Me.row_checkCell = sourceGrid.row_checkCell
End Sub

