Attribute VB_Name = "mdlFormulas"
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

'this function builds a hlookup_string
Function BuildVisitAnchorFormula(wsDriver As Worksheet, _
                                        dependentCurrVisitRow As Integer, dependentCurrVisitColumn As Integer, _
                                        driverVisitsRow As Integer, driverFirstColumn As Integer, driverLastColumn As Integer, _
                                        driverValuesRow As Integer, dependentValuesRow As Integer, _
                                        ByVal defaultOutput As String, ByVal visitNotFoundOutput As String, _
                                        formulaType As Integer)
'type 1
'=IF(OR(Q$9 = "", SUM(Arm_EMZ!$P$104:$BS$104) = 0),
'  0,
'  IFNA(
'    INDEX(Arm_EMZ!$P$104:$BS$104, MATCH(Q$9, Arm_EMZ!$P$9:$BS$9, 0)),
'    "visit NOT found; input manually"
'  )
')

'type 2
'=IF(OR(Q$9="",ISNA(MATCH(Q$9,Arm_EMZ!$P$9:$BS$9,0))),
'    "",
'    IF(INDEX(Arm_EMZ!$P$106:$BS$106,MATCH(Q$9,Arm_EMZ!$P$9:$BS$9,0))="",
'        "",
'        INDEX(Arm_EMZ!$P$106:$BS$106,MATCH(Q$9,Arm_EMZ!$P$9:$BS$9,0))
'    )
')

'type 3
'=IF(OR(Q$9 = "", SUM(Arm_EMZ!$P$105:$BS$105) = 0),
'  0,
'  IFNA(
'    INDEX(Arm_EMZ!$P$105:$BS$105, MATCH(Q$9, Arm_EMZ!$P$9:$BS$9, 0)),
'    IFERROR($P105 * Q104, "set hours above")
'  )
')

    Dim currVisit As String
    Dim driverVisitsRng As String
    Dim driverValuesRng As String
    
    Dim formulaString As String
    
    currVisit = Cells(dependentCurrVisitRow, dependentCurrVisitColumn).Address(columnabsolute:=False)
    
    With wsDriver
        driverVisitsRng = .Range(.Cells(driverVisitsRow, driverFirstColumn), .Cells(driverVisitsRow, driverLastColumn)).Address(external:=True)
    End With
                                    
    Select Case formulaType
    
        Case 1

            With wsDriver
                driverValuesRng = .Range(.Cells(driverValuesRow, driverFirstColumn), .Cells(driverValuesRow, driverLastColumn)).Address(external:=True)
            End With
 
            formulaString = "=IF(OR(" & currVisit & " = """", SUM(" & driverValuesRng & ") = 0)," & Chr(10) _
                                & String(2, Chr(32)) & defaultOutput & "," & Chr(10) _
                                & String(2, Chr(32)) & "IFNA(" & Chr(10) _
                                    & String(4, Chr(32)) & "INDEX(" & driverValuesRng & ", MATCH(" & currVisit & ", " & driverVisitsRng & ", 0))," & Chr(10) _
                                    & String(4, Chr(32)) & visitNotFoundOutput & Chr(10) _
                                & String(2, Chr(32)) & ")" & Chr(10) _
                            & ")"

        
        Case 2
            
            With wsDriver
                driverValuesRng = .Range(.Cells(driverValuesRow, driverFirstColumn), .Cells(driverValuesRow, driverLastColumn)).Address(external:=True)
            End With
            
            formulaString = "=IF(OR(" & currVisit & " = """", " & _
                                    "ISNA(MATCH(" & currVisit & "," & driverVisitsRng & " ,0)))," & Chr(10) _
                                    & String(4, Chr(32)) & defaultOutput & "," & Chr(10) _
                                    & String(4, Chr(32)) & "IF(INDEX(" & driverValuesRng & ",MATCH(" & currVisit & "," & driverVisitsRng & " ,0)) = """", " & Chr(10) _
                                        & String(8, Chr(32)) & defaultOutput & "," & Chr(10) _
                                        & String(8, Chr(32)) & "INDEX(" & driverValuesRng & ",MATCH(" & currVisit & "," & driverVisitsRng & " ,0))" & Chr(10) _
                                    & String(4, Chr(32)) & ")" & Chr(10) _
                                & ")"
        Case 3
            
            Dim budgetRateRng As String
            Dim hoursRng As String
            Dim driverHoursRng As String
            
            With wsDriver
                driverValuesRng = .Range(.Cells(driverValuesRow, driverFirstColumn), .Cells(driverValuesRow, driverLastColumn)).Address(external:=True)
                driverHoursRng = .Range(.Cells(driverValuesRow - 1, driverFirstColumn), .Cells(driverValuesRow - 1, driverLastColumn)).Address(external:=True)
            End With
            
            budgetRateRng = Cells(dependentValuesRow, dependentCurrVisitColumn - 1).Address(RowAbsolute:=False)
            hoursRng = Cells(dependentValuesRow - 1, dependentCurrVisitColumn).Address(RowAbsolute:=False, columnabsolute:=False)
                                            
            formulaString = "=IF(OR(" & currVisit & " = """", " & "SUM(" & driverValuesRng & ") = 0)," & Chr(10) _
                                    & String(2, Chr(32)) & defaultOutput & "," & Chr(10) _
                                    & String(2, Chr(32)) & "IFNA(" & Chr(10) _
                                        & String(4, Chr(32)) & "INDEX(" & driverValuesRng & ", MATCH(" & currVisit & ", " & driverVisitsRng & ", 0))," & Chr(10) _
                                        & String(4, Chr(32)) & "IFERROR(" & budgetRateRng & " * " & hoursRng & ", " & visitNotFoundOutput & ")" & Chr(10) _
                                    & String(2, Chr(32)) & ")" & Chr(10) _
                                & ")"

    End Select
                            
    BuildVisitAnchorFormula = formulaString

End Function

'generates a lookup formula using a procedure column as the structural anchor
Function BuildProcedureAnchorFormula(driverSheetName As String, dependentCurrProcedureRow As Integer, dependentCurrProcedureColumn As Integer, _
                            driverProceduresStartRow As Integer, driverProceduresColumn As Integer, driverProceduresEndRow As Integer, _
                            driverValuesColumn As Integer, blankProcedureOutput As Variant, defaultOutput As Variant, notFoundOutput As String)
                            
    'space - Chr (32)
    'double quotes - Chr(34)
    'line feed - Chr(10)
                                
    Dim dependentCurrProcedureCell As String
    Dim driverProceduresRange As String
    Dim driverValuesRange As String
        
    Dim formula As String
    
    dependentCurrProcedureCell = Cells(dependentCurrProcedureRow, dependentCurrProcedureColumn).Address(RowAbsolute:=False)
    driverProceduresRange = "'" & driverSheetName & "'!" _
                                    & Cells(driverProceduresStartRow, driverProceduresColumn).Address & ":" _
                                    & Cells(driverProceduresEndRow, driverProceduresColumn).Address
                                    
    driverValuesRange = "'" & driverSheetName & "'!" _
                                    & Cells(driverProceduresStartRow, driverValuesColumn).Address & ":" _
                                    & Cells(driverProceduresEndRow, driverValuesColumn).Address
        
                                                        
    'the following are vlookup_string(s) that this formula has to build
    
    'case 0
    
    '=IF($F11 = "",
    '  0,
    '  IFNA(
    '      INDEX(Arm_EMZ!$K$10:$K$97, XMATCH($F11, Arm_EMZ!$F$10:$F$97)),
    '      "*input 4 of 6*"
    '  )
    ')

    'case ""
    
    '=IF($F11 = "",
    '  'Budget Summary'!$F$13,
    '  IFNA(
    '    LET(
    '      result, INDEX(Arm_EMZ!$C$10:$C$97, XMATCH($F11, Arm_EMZ!$F$10:$F$97)),
    '      IF(result = "", "", result)
    '    ),
    '    "*input 1 of 6*"
    '  )
    ')
    
    Select Case defaultOutput
        Case 0, "0"

            formula = "=IF(" & dependentCurrProcedureCell & " = """"," _
                        & Chr(10) & String(2, Chr(32)) & blankProcedureOutput & "," _
                        & Chr(10) & String(2, Chr(32)) & "IFNA(" _
                            & Chr(10) & String(6, Chr(32)) & "INDEX(" & driverValuesRange & ", XMATCH(" & dependentCurrProcedureCell & ", " & driverProceduresRange & "))," _
                            & Chr(10) & String(6, Chr(32)) & notFoundOutput _
                        & Chr(10) & String(2, Chr(32)) & ")" _
                    & Chr(10) & ")"

        Case Chr(34) & Chr(34)
            
            formula = "=IF(" & dependentCurrProcedureCell & " = """"," _
                        & Chr(10) & String(2, Chr(32)) & blankProcedureOutput & "," _
                        & Chr(10) & String(2, Chr(32)) & "IFNA(" _
                            & Chr(10) & String(4, Chr(32)) & "LET(" _
                                & Chr(10) & String(6, Chr(32)) & "result, INDEX(" & driverValuesRange & ", XMATCH(" & dependentCurrProcedureCell & ", " & driverProceduresRange & "))," _
                                & Chr(10) & String(6, Chr(32)) & "IF(result = " & defaultOutput & ", " & defaultOutput & ", result)" _
                            & Chr(10) & String(4, Chr(32)) & ")," _
                            & Chr(10) & String(4, Chr(32)) & notFoundOutput _
                        & Chr(10) & String(2, Chr(32)) & ")" _
                    & Chr(10) & ")"


        Case Else
        
    End Select
    
    BuildProcedureAnchorFormula = formula
    
End Function

Function BuildBdgtSummArmNameFormula(armNameRng As Range)
                            
    'space - Chr (32)
    'double quotes - Chr(34)
    'line feed - Chr(10)
           
    Dim armNameCell As String
    Dim formula As String
    
    armNameCell = "'" & armNameRng.Parent.name & "'!" & armNameRng.Address
    
    formula = "=LET(" _
                    & Chr(10) & String(2, Chr(32)) & "armName, " & armNameCell & "," _
                    & Chr(10) & String(2, Chr(32)) & "hasLineBreak, NOT(ISERROR(FIND(CHAR(10) & ""Dependent:"", armName)))," _
                    & Chr(10) & String(2, Chr(32)) & "isDriver, NOT(ISERROR(SEARCH(""Dependent: No | Driver: Self"", armName)))," _
                    & Chr(10) & String(2, Chr(32)) & "part1, IF(isDriver, ""*DRIVER*""  & CHAR(10), """")," _
                    & Chr(10) & String(2, Chr(32)) & "part2, IF(hasLineBreak, LEFT(armName, FIND(CHAR(10) & ""Dependent:"", armName) - 1), armName)," _
                    & Chr(10) & String(2, Chr(32)) & "part1 & part2" _
                    & Chr(10) & ")"

                                
    
    BuildBdgtSummArmNameFormula = formula
    
End Function

'this function copy/pastes formulas on a sheet from source to destination
Sub CopyPasteFormulas(source As Range, destination As Range)

    source.Copy
    destination.PasteSpecial Paste:=xlPasteFormulas
    Application.CutCopyMode = False 'Clears Excel Cut/Copy

End Sub

Sub OverwriteFormulas(rng As Range)

    rng.value = rng.value
    rng.WrapText = False

End Sub

Function BuildAuditFormulaDynamic(wsDriver As Worksheet) As String
    Dim f As String
    
    'working formula
    '=LET(
    '  comment1, "=================== A1:ALM500 range within an arm we compare against, i.e. [arm]!A1:ALM500 ===================",
    '  sourceRange, Arm_EMZ!A1:ALM500,
    '  comment2, "=================== CONFIGURATION & SETUP ===================",
    '  targetRange, A1:ALK500,
    '  varianceMaxPercent, 0.01,
    '  varianceMaxValue, 100,
    '
    '  comment3, "=================== PART 1: TOTALS MISMATCH ENGINE ===================",
    '  sourceSegmentRaw, Arm_EMZ!Q8:BR8,
    '  sourceVisitRaw, Arm_EMZ!Q9:BR9,
    '  sourceTotalsRaw, Arm_EMZ!Q135:BR135,
    '  targetSegmentRaw, Q8:AT8,
    '  targetVisitRaw, Q9:AT9,
    '  targetTotalsRaw, Q135:AT135,
    '  sourceSegmentCut, TEXTBEFORE(sourceSegmentRaw & CHAR(10), CHAR(10)),
    '  targetSegmentCut, TEXTBEFORE(targetSegmentRaw & CHAR(10), CHAR(10)),
    '  sourceCompound, TRANSPOSE(sourceSegmentCut) & " " & TRANSPOSE(sourceVisitRaw),
    '  sourceTotals, ROUND(TRANSPOSE(sourceTotalsRaw), 2),
    '  targetCompound, TRANSPOSE(targetSegmentCut) & " " & TRANSPOSE(targetVisitRaw),
    '  targetTotals, ROUND(TRANSPOSE(targetTotalsRaw), 2),
    '  cleanSource, FILTER(HSTACK(sourceCompound, sourceTotals), TRIM(sourceCompound)<>""),
    '  cleanSourceVisits, INDEX(cleanSource,,1),
    '  cleanSourceTotals, INDEX(cleanSource,,2),
    '  matchedTargetTotals, XLOOKUP(cleanSourceVisits, targetCompound, targetTotals, 0),
    '  visitExists, ISNUMBER(MATCH(cleanSourceVisits, targetCompound, 0)),
    '  totalsMismatch, (cleanSourceTotals <> matchedTargetTotals),
    '  finalMask, visitExists * totalsMismatch,
    '  mismatchedVisits, FILTER(cleanSourceVisits, finalMask, "None"),
    '  targetSheetName, MID(CELL("filename", INDEX(sourceRange, 1, 1)), FIND("]", CELL("filename", INDEX(sourceRange, 1, 1))) + 1, 255),
    '  warningMessage, "?? Discrepancies Found | Sponsor Final Budget Totals on '" & targetSheetName & "' sheet don't match current arm totals for the following visits:",
    '  mismatchFinalResult, IF(INDEX(mismatchedVisits, 1) = "None", "", VSTACK(warningMessage, mismatchedVisits)),
    '  comment4, "=================== PART 2: VARIANCE CHECK ENGINE ===================",
    '  msgHead, "variance exceeds ",
    '  varianceRng, TRANSPOSE(Q136:AT136),
    '  totalsRng, TRANSPOSE(Q135:AT135),
    '  msgTail1, TEXT(varianceMaxPercent, "#.0%"),
    '  msgTail2, TEXT(varianceMaxValue, "$#,##0.00"),
    '  msgTail3, msgTail1 & " and " & msgTail2,
    '  condition1, IFERROR(ABS(varianceRng / totalsRng) > varianceMaxPercent, 0),
    '  condition2, ABS(varianceRng) > varianceMaxValue,
    '  condition3, condition1 * condition2,
    '  result, IFS( condition3, targetCompound & " | " & msgHead & msgTail3, condition1, targetCompound & " | " & msgHead & msgTail1, condition2, targetCompound & " | " & msgHead & msgTail2, TRUE, "" ),
    '  varianceList, FILTER(result, result <> "", "None"),
    '  varianceFinalResult, IF(INDEX(varianceList, 1) = "None", "", VSTACK("?? Exceeding Variances Found | Visits to review:", varianceList)),
    '  comment5, "=================== FINAL ASSEMBLY: STACK & CLEAN ===================",
    '  combinedStack, VSTACK(mismatchFinalResult, varianceFinalResult),
    '  IF(ROWS(FILTER(combinedStack, combinedStack <> "", "None")) = 1, "No discrepancies found", FILTER(combinedStack, combinedStack <> "", ""))
    ')
    
    ' --- GLOBAL DECLARATIONS & SETUP ---
    f = "=LET(" & Chr(10)
    f = f & "  comment1, ""=================== A1:ALM500 range within an arm we compare against, i.e. [arm]!A1:ALM500 ==================="", " & Chr(10)
    f = f & "  sourceRange, '" & wsDriver.name & "'!$A$1:$ALM$500, " & Chr(10)
    f = f & "  comment2, ""=================== CONFIGURATION & SETUP ==================="", " & Chr(10)
    f = f & "  targetRange, $A$1:$ALM$500, " & Chr(10)
    f = f & "  varianceMaxPercent, 0.01, " & Chr(10)
    f = f & "  varianceMaxValue, 100, " & Chr(10)
    f = f & "  segment, ""OnCore Segments"", " & Chr(10)
    f = f & "  visit, ""OnCore Visits"", " & Chr(10)
    f = f & "  sponsorTotals, ""Sponsor Totals"", " & Chr(10)
    f = f & "  firstVisit, ""Budget Rate"", " & Chr(10)
    f = f & "  lastVisit, ""Row Totals"", " & Chr(10)
    f = f & "  variance, ""Variance"", " & Chr(10)
    f = f & "  intrBdgtTotals, ""Intr Bdgt Totals"", " & Chr(10)
    f = f & "  sourceFirstRow, CHOOSEROWS(sourceRange, 1), " & Chr(10)
    f = f & "  sourceFirstCol, CHOOSECOLS(sourceRange, 1), " & Chr(10)
    f = f & "  targetFirstRow, CHOOSEROWS(targetRange, 1), " & Chr(10)
    f = f & "  targetFirstCol, CHOOSECOLS(targetRange, 1), " & Chr(10)
    f = f & "  sourceSegmentRow, MATCH(segment, sourceFirstCol, 0), " & Chr(10)
    f = f & "  sourceVisitRow, MATCH(visit, sourceFirstCol, 0), " & Chr(10)
    f = f & "  sourceTotalsRow, MATCH(sponsorTotals, sourceFirstCol, 0), " & Chr(10)
    f = f & "  targetSegmentRow, MATCH(segment, targetFirstCol, 0), " & Chr(10)
    f = f & "  targetVisitRow, MATCH(visit, targetFirstCol, 0), " & Chr(10)
    f = f & "  targetTotalsRow, MATCH(sponsorTotals, targetFirstCol, 0), " & Chr(10)
    f = f & "  targetVarianceRow, MATCH(variance, targetFirstCol, 0), " & Chr(10)
    f = f & "  targetIntrBdgtTotalsRow, MATCH(intrBdgtTotals, targetFirstCol, 0), " & Chr(10)
    f = f & "  sourceFirstVisitCol, MATCH(firstVisit, sourceFirstRow, 0) + 1, " & Chr(10)
    f = f & "  sourceLastVisitCol, MATCH(lastVisit, sourceFirstRow, 0) - 1, " & Chr(10)
    f = f & "  targetFirstVisitCol, MATCH(firstVisit, targetFirstRow, 0) + 1, " & Chr(10)
    f = f & "  targetLastVisitCol, MATCH(lastVisit, targetFirstRow, 0) - 1, " & Chr(10)
    f = f & "  sourceColCount, (sourceLastVisitCol - sourceFirstVisitCol) + 1, " & Chr(10)
    f = f & "  targetColCount, (targetLastVisitCol - targetFirstVisitCol) + 1, " & Chr(10)
    
    ' --- PART 1: TOTALS MISMATCH ENGINE ---
    f = f & "  comment3, ""=================== PART 1: TOTALS MISMATCH ENGINE ==================="", " & Chr(10)
    f = f & "  sourceSegmentRaw, CHOOSEROWS(CHOOSECOLS(sourceRange, SEQUENCE(1, sourceColCount, sourceFirstVisitCol)), sourceSegmentRow), " & Chr(10)
    f = f & "  sourceVisitRaw, CHOOSEROWS(CHOOSECOLS(sourceRange, SEQUENCE(1, sourceColCount, sourceFirstVisitCol)), sourceVisitRow), " & Chr(10)
    f = f & "  sourceTotalsRaw, CHOOSEROWS(CHOOSECOLS(sourceRange, SEQUENCE(1, sourceColCount, sourceFirstVisitCol)), sourceTotalsRow), " & Chr(10)
    f = f & "  targetSegmentRaw, CHOOSEROWS(CHOOSECOLS(targetRange, SEQUENCE(1, targetColCount, targetFirstVisitCol)), targetSegmentRow), " & Chr(10)
    f = f & "  targetVisitRaw, CHOOSEROWS(CHOOSECOLS(targetRange, SEQUENCE(1, targetColCount, targetFirstVisitCol)), targetVisitRow), " & Chr(10)
    f = f & "  targetTotalsRaw, CHOOSEROWS(CHOOSECOLS(targetRange, SEQUENCE(1, targetColCount, targetFirstVisitCol)), targetTotalsRow), " & Chr(10)
    f = f & "  sourceSegmentCut, TEXTBEFORE(sourceSegmentRaw & CHAR(10), CHAR(10)), " & Chr(10)
    f = f & "  targetSegmentCut, TEXTBEFORE(targetSegmentRaw & CHAR(10), CHAR(10)), " & Chr(10)
    f = f & "  sourceCompound, TRANSPOSE(sourceSegmentCut) & "" "" & TRANSPOSE(sourceVisitRaw), " & Chr(10)
    f = f & "  sourceTotals, ROUND(TRANSPOSE(sourceTotalsRaw), 2), " & Chr(10)
    f = f & "  targetCompound, TRANSPOSE(targetSegmentCut) & "" "" & TRANSPOSE(targetVisitRaw), " & Chr(10)
    f = f & "  targetTotals, ROUND(TRANSPOSE(targetTotalsRaw), 2), " & Chr(10)
    f = f & "  cleanSource, FILTER(" & Chr(10)
    f = f & "    HSTACK(sourceCompound, sourceTotals), " & Chr(10)
    f = f & "    TRIM(sourceCompound) <> """"" & Chr(10)
    f = f & "  ), " & Chr(10)
    f = f & "  cleanSourceVisits, INDEX(cleanSource, , 1), " & Chr(10)
    f = f & "  cleanSourceTotals, INDEX(cleanSource, , 2), " & Chr(10)
    f = f & "  matchedTargetTotals, XLOOKUP(cleanSourceVisits, targetCompound, targetTotals, 0), " & Chr(10)
    f = f & "  visitExists, ISNUMBER(MATCH(cleanSourceVisits, targetCompound, 0)), " & Chr(10)
    f = f & "  totalsMismatch, (cleanSourceTotals <> matchedTargetTotals), " & Chr(10)
    f = f & "  finalMask, visitExists * totalsMismatch, " & Chr(10)
    f = f & "  mismatchedVisits, FILTER(cleanSourceVisits, finalMask, ""None""), " & Chr(10)
    f = f & "  targetSheetName, " & Chr(34) & Chr(39) & wsDriver.name & Chr(39) & Chr(34) & ", " & Chr(10)
    f = f & "  emoji , Unichar(9888) & Unichar(65039), " & Chr(10)
    f = f & "  warningMessage, emoji & "" Potential Discrepancies Found | Common visit totals such as at Screening, EOT, SFU, and FU must match across arms " _
            & "if the procedures/costs are the same across multiple arms; other treatment phase visits with the same segment-visit name combinations don't have " _
            & "to match. If the cost for Screening, EOT, SFU, and FU vary between arms, please contact the calendar builder with a request to add arm-specific " _
            & "visits. The following visits on '" & wsDriver.name & "' and the current arm have the same names and different 'Sponsor Final Budget Totals':"", " & Chr(10)
    f = f & "  mismatchFinalResult, IF(" & Chr(10)
    f = f & "    INDEX(mismatchedVisits, 1) = ""None"", " & Chr(10)
    f = f & "    """", " & Chr(10)
    f = f & "    VSTACK(warningMessage, mismatchedVisits)" & Chr(10)
    f = f & "  ), " & Chr(10)
    
    ' --- PART 2: VARIANCE CHECK ENGINE ---
    f = f & "  comment4, ""=================== PART 2: VARIANCE CHECK ENGINE ==================="", " & Chr(10)
    f = f & "  msgHead, ""variance exceeds "", " & Chr(10)
    f = f & "  varianceRng, TRANSPOSE(CHOOSEROWS(CHOOSECOLS(targetRange, SEQUENCE(1, targetColCount, targetFirstVisitCol)), targetVarianceRow)), " & Chr(10)
    f = f & "  totalsRng, TRANSPOSE(CHOOSEROWS(CHOOSECOLS(targetRange, SEQUENCE(1, targetColCount, targetFirstVisitCol)), targetIntrBdgtTotalsRow)), " & Chr(10)
    f = f & "  msgTail1, TEXT(varianceMaxPercent, ""#.0%""), " & Chr(10)
    f = f & "  msgTail2, TEXT(varianceMaxValue, ""$#,##0.00""), " & Chr(10)
    f = f & "  msgTail3, msgTail1 & "" and "" & msgTail2, " & Chr(10)
    f = f & "  condition1, IFERROR(ABS(varianceRng / totalsRng) > varianceMaxPercent, 0), " & Chr(10)
    f = f & "  condition2, ABS(varianceRng) > varianceMaxValue, " & Chr(10)
    f = f & "  condition3, condition1 * condition2, " & Chr(10)
    f = f & "  result, IFS(" & Chr(10)
    f = f & "    condition3, targetCompound & "" | "" & msgHead & msgTail3, " & Chr(10)
    f = f & "    condition1, targetCompound & "" | "" & msgHead & msgTail1, " & Chr(10)
    f = f & "    condition2, targetCompound & "" | "" & msgHead & msgTail2, " & Chr(10)
    f = f & "    TRUE, """"" & Chr(10)
    f = f & "  ), " & Chr(10)
    f = f & "  varianceList, FILTER(result, result <> """", ""None""), " & Chr(10)
    f = f & "  varianceFinalResult, IF(" & Chr(10)
    f = f & "    INDEX(varianceList, 1) = ""None"", " & Chr(10)
    f = f & "    """", " & Chr(10)
    f = f & "    VSTACK(emoji & "" Exceeding Variances Found | Visits to review:"", varianceList)" & Chr(10)
    f = f & "  ), " & Chr(10)
    f = f & "  comment5, ""=================== FINAL ASSEMBLY: STACK & CLEAN ==================="", " & Chr(10)
    f = f & "  combinedStack, VSTACK(mismatchFinalResult, varianceFinalResult), " & Chr(10)
    f = f & "  IF(ROWS(FILTER(combinedStack, combinedStack <> """", ""None"")) = 1, ""No Discrepancies Found"", FILTER(combinedStack, combinedStack <> """", """"))" & Chr(10)
    f = f & ")"
    
    ' Assign back to function caller
    BuildAuditFormulaDynamic = f
End Function


