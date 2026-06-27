VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGrid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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
Public column_cost As Integer
Public column_firstVisit As Integer
Public column_lastVisit As Integer
Public column_horizontalTotals As Integer
Public column_onCoreComments As Integer

Public row_armName As Integer
Public row_oncoreSegments As Integer
Public row_oncoreVisits As Integer
Public row_sponsorVisits As Integer
Public row_firstProcedure As Integer
Public row_lastOncoreProcedure As Integer
Public row_lastProcedure As Integer
Public row_firstAdminEffort As Integer
Public row_lastAdminEffort As Integer
Public row_intrBdgtTotals As Integer
Public row_sponsorTotals As Integer
Public row_variance As Integer
Public row_checkCell As Integer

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
    column_cost = FindColumn(ws, "Cost")
    column_firstVisit = FindColumn(ws, "First Visit")
    column_lastVisit = FindColumn(ws, "Last Visit")
    column_horizontalTotals = FindColumn(ws, "Row Totals")
    column_onCoreComments = FindColumn(ws, "OnCore Comments")
    
    row_armName = FindRow(ws, "Arm Name")
    row_oncoreSegments = FindRow(ws, "OnCore Segments")
    row_oncoreVisits = FindRow(ws, "OnCore Visits")
    row_sponsorVisits = FindRow(ws, "Sponsor Visits")
    row_firstProcedure = FindRow(ws, "First Procedure")
    row_lastOncoreProcedure = FindRow(ws, "Last OnCore Procedure")
    row_lastProcedure = FindRow(ws, "Last Procedure")
    row_firstAdminEffort = FindRow(ws, "First Admin Effort")
    row_lastAdminEffort = FindRow(ws, "Last Admin Effort")
    row_intrBdgtTotals = FindRow(ws, "Intr Bdgt Totals")
    row_sponsorTotals = FindRow(ws, "Sponsor Totals")
    row_variance = FindRow(ws, "Variance")
    row_checkCell = FindRow(ws, "Check")
    
End Sub

'Private Function FindRow(ws As Worksheet, target As String) As Integer
''function looks for a target text within the first column from row 1 to row 500 and returns the row
''the target is found on or 0 if the target is not found
'
'    Dim searchRange As Range
'    Dim foundCell As Range
'
'    With ws
'        Set searchRange = .Range(.Cells(1, 1), .Cells(500, 1))
'    End With
'
'    ' Execute the search (xlWhole whole matches only, case-insensitive)
'    Set foundCell = searchRange.Find(What:=target, _
'                                     LookIn:=xlValues, _
'                                     LookAt:=xlWhole, _
'                                     SearchOrder:=xlByRows, _
'                                     SearchDirection:=xlNext, _
'                                     MatchCase:=False)
'
'    ' Return the row number if found, otherwise return 0
'    If Not foundCell Is Nothing Then
'        FindRow = foundCell.Row
'    Else
'        FindRow = 0
'    End If
'End Function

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

'Private Function FindColumn(ws As Worksheet, target As String) As Integer
''function looks for a target text within the first row from column A to column ALL (count 1,000)
''and returns the column the target is found on or 0 if the target is not found
'
'    Dim searchRange As Range
'    Dim foundCell As Range
'
'    With ws
'        Set searchRange = .Range(.Cells(1, 1), .Cells(1, 1000))
'    End With
'
'    ' Execute the search (xlWhole whole matches only, case-insensitive)
'    Set foundCell = searchRange.Find(What:=target, _
'                                     LookIn:=xlValues, _
'                                     SearchOrder:=xlByColumns, _
'                                     SearchDirection:=xlNext, _
'                                     LookAt:=xlWhole, _
'                                     MatchCase:=False)
'
'    ' Return the row number if found, otherwise return 0
'    If Not foundCell Is Nothing Then
'        FindColumn = foundCell.Column
'    Else
'        FindColumn = 0
'    End If
'End Function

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
    Me.column_cost = sourceGrid.column_cost
    Me.column_firstVisit = sourceGrid.column_firstVisit
    Me.column_lastVisit = sourceGrid.column_lastVisit
    Me.column_horizontalTotals = sourceGrid.column_horizontalTotals
    Me.column_onCoreComments = sourceGrid.column_onCoreComments

    ' Copy all row indexes
    Me.row_armName = sourceGrid.row_armName
    Me.row_oncoreSegments = sourceGrid.row_oncoreSegments
    Me.row_oncoreVisits = sourceGrid.row_oncoreVisits
    Me.row_sponsorVisits = sourceGrid.row_sponsorVisits
    Me.row_firstProcedure = sourceGrid.row_firstProcedure
    Me.row_lastOncoreProcedure = sourceGrid.row_lastOncoreProcedure
    Me.row_lastProcedure = sourceGrid.row_lastProcedure
    Me.row_firstAdminEffort = sourceGrid.row_firstAdminEffort
    Me.row_lastAdminEffort = sourceGrid.row_lastAdminEffort
    Me.row_intrBdgtTotals = sourceGrid.row_intrBdgtTotals
    Me.row_sponsorTotals = sourceGrid.row_sponsorTotals
    Me.row_variance = sourceGrid.row_variance
    Me.row_checkCell = sourceGrid.row_checkCell
End Sub

