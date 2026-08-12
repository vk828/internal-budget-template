Attribute VB_Name = "mdlInitialImport"
'###############################################################################################################################
'[VK 21July23] Between Spring 2022 and Summer 2023 Vadim Krifuks and Man Ming Tse with involvement of other OCTA staff
'redesigned OCTA Internal Budget Template. The initial release, which took place in July 2022, was followed by iterative
'releases throughout the following year. These incremental improvements largely polished the design and completed automation.
'The excel workbook was largely redesigned and code rewritten.
'While general billing grid import remained, the template has been mostly redesigned to have flexibility, clarity and
'consistency. Vadim and Man Ming expect to introduce future improvements but expect them to be of a smaller scale.
'###############################################################################################################################

'this module for import of Billing grid
Option Explicit ' Force explicit variable declaration

Dim ProtocolNo              As String
Dim PI                      As String
Dim CalendarVersion         As String
Dim Sponsor                 As String
Dim ContractNo              As String
Dim ShortTitle              As String
Dim armName                 As String


Private Sub Button1_Click()
    Data_collection
End Sub

Function Budget_macro_Select_File_Or_Files_Mac()
'Updated RTill 01-18-2021
'Function to import billing grid on macbook
'Source derived from MS website: https://docs.microsoft.com/en-us/previous-versions/office/developer/office-2010/hh710200(v=office.14)?redirectedfrom=MSDN
    
    Dim MyPath As String
    Dim MyScript As String
    Dim MyFile As String
    Dim Fname As String
    Dim mybook As Workbook
    
    On Error Resume Next
    MyPath = MacScript("return (path to documents folder) as String")
    'Or use MyPath = "Macintosh HD:Users:Ron:Desktop:TestFolder:"
    
    ' In the following statement, change true to false in the line "multiple
    ' selections allowed true" if you do not want to be able to select more
    ' than one file. Additionally, if you want to filter for multiple files, change
    ' {""com.microsoft.Excel.xls""} to
    ' {""com.microsoft.excel.xls"",""public.comma-separated-values-text""}
    ' if you want to filter on xls and csv files, for example.
    MyScript = _
        "set applescript's text item delimiters to "","" " & vbNewLine & _
        "set theFiles to (choose file of type " & _
        " {""org.openxmlformats.spreadsheetml.sheet""} " & _
        "with prompt ""Please select a file or files"" default location alias """ & _
        MyPath & """ multiple selections allowed false) as string" & vbNewLine & _
        "set applescript's text item delimiters to """" " & vbNewLine & _
        "return theFiles"
        
    MyFile = MacScript(MyScript)
    
    Budget_macro_Select_File_Or_Files_Mac = MyFile
   
End Function



Sub Data_collection()
'main routine to import billing grid
    
    Dim billingGrid_lastRowWithChildRows                As Integer
    Dim billingGrid_lastRowAfterChildRowsRemoved                As Long
    Dim billingGrid_lastColumn              As Long
    Dim wkb_template            As Workbook                 'Template
    Dim wkb_billing_grid        As Workbook                 'Billing Grid

    Dim Sname                   As String
    Dim firstArmSname           As String                   'name of the first arm; arm where procedures are priced
    Dim cur_sheet               As Worksheet
    Dim ColumnLetter            As String
    Dim wsDriver As Worksheet
    Dim wsDependent As Worksheet
    
    Dim numberOfProcedures                      As Integer
    Dim numberOfVisits                          As Integer
    Dim currSheetGrid As New clsGrid
    
'    Dim budgetDetails_otherCostColumn             As Integer
'    Dim bundledRates_firstProcedureRow         As Integer
'    Dim bundledRates_firstBundledCostRow       As Integer
'    Dim bundledRates_nextProcedureNumberOfRowsJump         As Integer
'    Dim bundledRates_procedureColumn              As Integer
'    Dim bundledRates_bundledCostColumn            As Integer
                
'    Dim budgetDetails_armNameRow               As Integer
'    Dim budgetDetails_firstProcedureRow        As Integer
    Dim budgetDetails_lastProcedureRow        As Integer
'    Dim budgetDetails_visitNamesIdsRow             As Integer
'    Dim budgetDetails_UserDefinedVisitNamesStartRow        As Integer
    Dim budgetDetails_oncoreSegmentsRow       As Integer
    Dim budgetDetails_oncoreVisitsRow       As Integer
    Dim buddetDetails_piAdminHrsRow     As Integer
    
'    Dim budgetDetails_armNameColumn               As Integer
'    Dim budgetDetails_cptCodesColumn
'    Dim budgetDetails_lastVisitColumn           As Integer
'    Dim budgetDetails_ibProcedureIdsColumn        As Integer
'    Dim budgetDetails_firstVisitColumn            As Integer
'    Dim budgetDetails_oncoreProceduresColumn      As Integer
'    Dim budgetDetails_oncoreCommentsColumn         As Integer
    Dim budgetDetails_numberOfDefaultProcedureRows         As Integer
    
'    Dim budgetDetails_grand_arm_totals_column As Integer
'    Dim budgetDetails_original_bch_portion_arm_totals_column As Integer
'    Dim budgetDetails_curr_bch_portion_arm_totals_column As Integer
'    Dim budgetDetails_bch_portion_arm_totals_title_row As Integer
'    Dim budgetDetails_bch_portion_title As String
    
'no longer used    budgetDetails_grand_arm_totals_column = 37
'no longer used    budgetDetails_original_bch_portion_arm_totals_column = 48
'no longer used    budgetDetails_bch_portion_arm_totals_title_row = 3
'no longer used    budgetDetails_bch_portion_title = "BCH OAK Component of Grand Totals"
    
    'set col and row for "arm name" cell
    'all other rows and columns are calculated off the set col and row
    
'no longer used    bundledRates_firstProcedureRow = 28
'no longer used    bundledRates_firstBundledCostRow = 39
'no longer used    bundledRates_nextProcedureNumberOfRowsJump = 1 + (bundledRates_firstBundledCostRow - bundledRates_firstProcedureRow) + 1
'no longer used    bundledRates_procedureColumn = 15
'no longer used    bundledRates_bundledCostColumn = bundledRates_procedureColumn + 8
    
'    Dim budgetDetails_firstLocalAssumptionRow   As Integer
'    Dim budgetDetails_localAssumptionsMainColumn       As Integer
    
'    Dim invoicesProcedures_firstLocalAssumptionRow   As Integer
'    Dim invoicesProcedures_localAssumptionsColumn       As Integer
    
'    Dim invoicesAdministrative_firstLocalAssumptionRow   As Integer
'    Dim invoicesAdministrative_localAssumptionsColumn       As Integer
    
'    Dim bundledRates_firstLocalAssumptionRow   As Integer
'    Dim bundledRates_localAssumptionsColumn       As Integer
    
'    Dim medCenterQuote_firstLocalAssumptionRow   As Integer
'    Dim medCenterQuote_localAssumptionsColumn       As Integer

'    Dim budgetDetails_localAssumptionsPisRateRow As Integer
'    Dim budgetDetails_localAssumptionsInflationAdjustedRateColumn As Integer
     
'no longer used    budgetDetails_firstLocalAssumptionRow = 14
'no longer used    budgetDetails_localAssumptionsMainColumn = 33
    
'no longer used    budgetDetails_localAssumptionsPisRateRow = budgetDetails_firstLocalAssumptionRow + 9
'no longer used    budgetDetails_localAssumptionsInflationAdjustedRateColumn = budgetDetails_localAssumptionsMainColumn + 1

'no longer used    invoicesProcedures_firstLocalAssumptionRow = 13
'no longer used    invoicesProcedures_localAssumptionsColumn = 35
    
'no longer used    invoicesAdministrative_firstLocalAssumptionRow = 13
'no longer used    invoicesAdministrative_localAssumptionsColumn = 33
    
'no longer used    bundledRates_firstLocalAssumptionRow = 7
'no longer used    bundledRates_localAssumptionsColumn = 23
    
'no longer used    medCenterQuote_firstLocalAssumptionRow = 7
'no longer used    medCenterQuote_localAssumptionsColumn = 24
       
'    Dim budgetDetails_pisTotalEffortRow As Integer                'row - PI total effort
'    Dim budgetDetails_pisTotalEffortColumn As Integer                'col - PI total effort
    
'no longer used    budgetDetails_pisTotalEffortRow = budgetDetails_officialVisitNamesTopRow + 3
       
'no longer used    Dim budgetSummary_curArmNameRowEffortTable  As Integer
'no longer used    Dim budgetSummary_curArmNameRowBudgetTable  As Integer
    Dim sheetInsertionPlaceIndex As Integer                         'sheet index is used as a starting point for inserting arm sheets
     
    Dim ws  As Worksheet
    Dim j As Integer
    Dim i As Integer
    Dim billingGrid_firstArmSheetNumber As Integer
    Dim armName As String
    Dim r2 As Integer
    Dim k As Integer
    Dim ColumnLetter1 As String
    Dim lastColumn1 As Integer
    
    Dim scheduleSourceRange As Range      'variable to transfer schedule
    Dim scheduleTargetRange As Range      'variable to transfer schedule

    Dim ws_currBudgetDetails As Worksheet
    
    'Prevent screen updates during macro
    Application.StatusBar = "Starting import... "
    Application.ScreenUpdating = False
    
    'turn off calculation to speed up the code
    Application.Calculation = xlManual
    
    'Unprotect workbook to allow changes
    ActiveWorkbook.Unprotect
   
   'VK 14Mar25 no reason to unprotect and protect sheets. We will keep all sheets
   'in the correct state and protect "Budget Summary" at the end of import
    ''Unprotect each sheet within the workbook
    'For Each ws In Worksheets
    '   ws.Unprotect
    'Next ws
    
    'Assigning name for this Workbook (Template file)
    Set wkb_template = ActiveWorkbook
    
    sheetInsertionPlaceIndex = wkb_template.Sheets("Invoices_Procedures").Index
    
    Call OpenBillingGrid
    Call SetWorkbookAutoSave(ActiveWorkbook, False) 'turn off autosave
    
    Set wkb_billing_grid = ActiveWorkbook
    
    Call get_protocol_info(wkb_billing_grid)
    
    'Loop through all arm-specific billing grids, ignoring other sheets
    j = 0
    For i = 1 To Sheets.Count
        wkb_billing_grid.Sheets(i).Activate
        Set cur_sheet = ActiveWorkbook.Worksheets(i)
        If Not cur_sheet.Name Like "CA_generat*" _
        And Not cur_sheet.Name Like "Protocol Information" _
        And Not cur_sheet.Name Like "Billing Designation Legend" _
        And Not cur_sheet.Name Like "Footnote Legend" _
        And Not cur_sheet.Name Like "QCT Checklist" Then
            j = j + 1
          
            armName = cur_sheet.Name
            armName = Replace(armName, " ", "_")
            
            'shortening the name may cause errors
            'Ex: "1-DoseEsc" and "2-DoseEsc" would both produce "DoseEsc"
            armName = Right(armName, Len(armName) - InStr(armName, "-"))
            
            armName = Replace(armName, "-", "_")
            
            'Status bar update
            Application.ScreenUpdating = True
            Application.StatusBar = "Import in progress... importing arm " & armName
            Application.ScreenUpdating = False
                        
            If j = 1 Then
                
                billingGrid_firstArmSheetNumber = i
                
                'insert columns for copying event codes then CPT codes
                Sheets(i).Columns("B:C").Insert shift:=xlToRight
                billingGrid_lastRowWithChildRows = Sheets(i).Range("A" & Rows.Count).End(xlUp).Row
    
                'Extracting Event Code (88------) from Child rows of Procedures
                Sheets(i).Select
                Range("B5").Formula = "=IFERROR(LEFT(IF(FIND(""(88"",TRIM(R[1]C[-1])),RIGHT(TRIM(R[1]C[-1]),9),""""),8),"""")"
                Sheets(i).Range("B5").Select
                Selection.AutoFill destination:=Range("B5:B" & billingGrid_lastRowWithChildRows), Type:=xlFillDefault
                                
                'manual calculate
                Calculate
                
                Range("B:B").Copy
                Range("B" & 1).Select
                Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
                Application.CutCopyMode = False 'Clears Excel Cut/Copy
                
                Range("B5:B" & billingGrid_lastRowWithChildRows).Select
                With Selection
                    Selection.NumberFormat = "General"
                    .Value = .Value
                End With

                'Delete Child Rows
                Call delete_child_rows(Sheets(i), 5, billingGrid_lastRowWithChildRows)
                
                'Lookup CPT Code from Event Code in Common Procedures sheet of Template
                Sheets(i).Select
                billingGrid_lastRowAfterChildRowsRemoved = Sheets(i).Range("A" & Rows.Count).End(xlUp).Row
                
                'number of procedures that are listed on the Billing Grid
                numberOfProcedures = billingGrid_lastRowAfterChildRowsRemoved - 4
                
                For r2 = 5 To billingGrid_lastRowAfterChildRowsRemoved
                    Range("C" & r2).Value = Application.IfError(Application. _
                    VLookup(Sheets(i).Range("B" & r2), wkb_template.Sheets("Common Procedures").Range("G:L"), 3, False), "")
                Next
                
                With Sheets(i)
                    .Columns("B:B").Delete
                    billingGrid_lastColumn = .Cells(1, .Columns.Count).End(xlToLeft).Column
                End With
                
                'Remove Footnotes from procedure names, visit headers, and visit grid
                Call remove_footnotes(ActiveSheet.Range(Cells(4, 1), Cells(billingGrid_lastRowAfterChildRowsRemoved, billingGrid_lastColumn - 1)).Cells)
            
                'trim procedure descriptions to remove potential leading space characters
                Call trim_procedure_descriptons(ActiveSheet.Range(Cells(5, 1), Cells(billingGrid_lastRowAfterChildRowsRemoved, 1)))
            Else
                
                'insert a column to match the structure of the first arm
                Sheets(i).Columns("B:B").Insert shift:=xlToRight
                billingGrid_lastRowWithChildRows = Sheets(i).Cells(Rows.Count, 1).End(xlUp).Row
                                
                'Delete Child Rows
                Call delete_child_rows(Sheets(i), 5, billingGrid_lastRowWithChildRows)
                                
                With Sheets(i)
                    billingGrid_lastRowAfterChildRowsRemoved = .Cells(.Rows.Count, 1).End(xlUp).Row
                    billingGrid_lastColumn = .Cells(1, .Columns.Count).End(xlToLeft).Column
                    
                    'copy/paste procedure descriptions from the first arm to avoid removing footnotes
                    With wkb_billing_grid.Sheets(billingGrid_firstArmSheetNumber)
                        .Range(.Cells(5, 1), .Cells(billingGrid_lastRowAfterChildRowsRemoved, 1)).Copy
                    End With
                    .Cells(5, 1).PasteSpecial
                    Application.CutCopyMode = False 'Clears Excel Cut/Copy
                
                    'Remove Footnotes from visit headers, and visit grid
                    Call remove_footnotes(.Range(.Cells(4, 3), .Cells(billingGrid_lastRowAfterChildRowsRemoved, billingGrid_lastColumn - 1)).Cells)
                End With
                
            End If
            
            numberOfVisits = billingGrid_lastColumn - 4
                                    
            'Add Budget Details sheet to the template
            wkb_template.Activate
            wkb_template.Sheets("Arm_Template").Activate
            ActiveSheet.Copy after:=Worksheets(sheetInsertionPlaceIndex + j - 1)
            
            Set ws_currBudgetDetails = ActiveSheet
            ws_currBudgetDetails.Name = Left("Arm_" & armName, 31)
            Sname = ws_currBudgetDetails.Name
            
            'map grid
            currSheetGrid.MapSheet ws_currBudgetDetails
            
'            'rows
''            budgetDetails_armNameRow = Utilities.FindRow(sht_firstBudgetDetails, "Arm Name")
''            budgetDetails_oncoreSegmentsRow = Utilities.FindRow(sht_firstBudgetDetails, "OnCore Segments")
''            budgetDetails_oncoreVisitsRow = Utilities.FindRow(sht_firstBudgetDetails, "OnCore Visits")
''            budgetDetails_firstProcedureRow = Utilities.FindRow(sht_firstBudgetDetails, "First Procedure")
''            budgetDetails_lastProcedureRow = Utilities.FindRow(sht_firstBudgetDetails, "Last Procedure")
''            buddetDetails_piAdminHrsRow = Utilities.FindRow(sht_firstBudgetDetails, "First Admin Effort")
'
'            'columns
''            budgetDetails_oncoreProceduresColumn = Utilities.FindColumn(sht_firstBudgetDetails, "OnCore Procedures")
''            budgetDetails_armNameColumn = budgetDetails_oncoreProceduresColumn
''            budgetDetails_cptCodesColumn = Utilities.FindColumn(sht_firstBudgetDetails, "CPT Code")
''            budgetDetails_firstVisitColumn = Utilities.FindColumn(sht_firstBudgetDetails, "First Visit")
''            budgetDetails_lastVisitColumn = Utilities.FindColumn(sht_firstBudgetDetails, "Last Visit")
''            budgetDetails_oncoreCommentsColumn = Utilities.FindColumn(sht_firstBudgetDetails, "OnCore Comments")

            budgetDetails_numberOfDefaultProcedureRows = currSheetGrid.row_lastProcedurePlus1 - currSheetGrid.row_firstProcedure

            'write title for oakland column
            'this becomes the search by element later when we connect elements on Budget Summary
'no longer used            Cells(budgetDetails_bch_portion_arm_totals_title_row, budgetDetails_original_bch_portion_arm_totals_column).Value = budgetDetails_bch_portion_title
            
            If j = 1 Then
                firstArmSname = Sname   'store first Arm name
                Call mdlDriver.UpdateArmNameDependentAndDriver(wkb_template.Sheets(Sname), wkb_billing_grid.Sheets(i).Cells(1, 1))
            Else
                Call mdlDependent.UpdateArmNameDependentAndDriver(wkb_template.Sheets(Sname), firstArmSname, wkb_billing_grid.Sheets(i).Cells(1, 1))
            End If
            
            'link arm to global assumptions
'            Call connect_to_global_assumptions(wkb_template, _
                                                Sname, _
                                                budgetDetails_firstLocalAssumptionRow, _
                                                budgetDetails_localAssumptionsMainColumn, _
                                                firstArmSname)
            
            'Insert rows & columns in Template & copy data from Source file
            'first, copy over arm name from billing grid to budget
            'wkb_billing_grid.Sheets(i).Activate
            'Sheets(i).Select
            
            'Call mdlDriver.UpdateArmName(wkb_template.Sheets(Sname), wkb_billing_grid.Sheets(i).Cells(1, 1))
            
            'wkb_template.Sheets(Sname).Activate
            'Cells(currSheetGrid.row_armName, currSheetGrid.column_onCoreProcedures).Select
            'Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
            'Application.CutCopyMode = False 'Clears Excel Cut/Copy
            
            'second, insert on budget enough rows/columns to fit procedures/visits
            Cells(currSheetGrid.row_firstProcedure, 1).Activate

            ActiveCell.EntireRow.Copy
            Range(ActiveCell.Offset(1, 0), ActiveCell.Offset((numberOfProcedures - 1), 0)).EntireRow.Insert shift:=xlDown
            'clear labels in the first column except 'first procedure' and 'last procedure'
            Range(ActiveCell.Offset(1, 0), ActiveCell.Offset((numberOfProcedures - 1), 0)).Clear
            
            Cells(1, currSheetGrid.column_lastVisitPlus1 - 1).Activate
                        
            'insert columns
            ActiveCell.EntireColumn.Copy
            
            If numberOfVisits > 0 Then
                Range(ActiveCell, ActiveCell.Offset(0, (numberOfVisits - 1))).EntireColumn.Insert shift:=xlToRight
            
            End If
            
            'after rows and columns were inserted, update mapping
            currSheetGrid.MapSheet ws_currBudgetDetails

'            'populate Internal Budget Visit Name IDs
'            Cells(budgetDetails_visitNamesIdsRow, budgetDetails_visitToCopyColumn - 1).Activate
'
'            For k = 0 To (numberOfVisits + 1)
'                ActiveCell.Offset(0, k).Value = (k + 1)
'            Next
            
'            'populate Internal Budget Procedure IDs
'            Cells(driversheetgrid.row_firstProcedure, budgetDetails_ibProcedureIdsColumn).Activate
'            For k = 0 To (numberOfProcedures + budgetDetails_numberOfDefaultProcedureRows - 2)
'                ActiveCell.Offset(k, 0).Value = (k + 1)
'            Next
            
            'third, copy all procedures from billing grid to internal budget
            wkb_billing_grid.Sheets(i).Activate
            Sheets(i).Select
            Range("A5:A" & billingGrid_lastRowAfterChildRowsRemoved).Copy
            wkb_template.Sheets(Sname).Activate
            Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_onCoreProcedures).Select
            
            Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
            Application.CutCopyMode = False 'Clears Excel Cut/Copy
            
            ' Set the column width, enable text wrapping, and auto-fit height
            With currSheetGrid.ws.Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_onCoreProcedures).Resize(numberOfProcedures, 1)
                .EntireColumn.ColumnWidth = 60
                .WrapText = True
                'manual calculate
                Calculate
                .EntireRow.AutoFit
            End With
            
            'if this is the first arm, copy CPT Codes and add vlookup logic to "Arm_Template" and "Invoices_Procedures" worksheets
            If j = 1 Then
                               
                wkb_billing_grid.Sheets(i).Range("B5:B" & billingGrid_lastRowAfterChildRowsRemoved).Copy
                wkb_template.Sheets(Sname).Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_cptCode).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
                Application.CutCopyMode = False 'Clears Excel Cut/Copy
                                
                Set wsDriver = wkb_template.Sheets(firstArmSname)
                Set wsDependent = wkb_template.Sheets("Arm_Template")
                
                Call mdlDriver.AddAuditFormula(wsDriver)
                
                Call mdlDependent.MakeSheetDependent(wsDriver, wsDependent)
                
                Call mdlInvProcedures.MakeSheetDependent(wsDriver)


'TO DO'AddLookupFormulaToInvProceduresSheet(driver sheet, dependent sheet) - later
                


            End If
            
            
            'fourth, copy all billing designations and paste into budget
            wkb_billing_grid.Sheets(i).Activate
            Sheets(i).Select
            ColumnLetter = Split(Cells(1, billingGrid_lastColumn - 1).Address, "$")(1)
            
            'add_segment_names_to_all_columns
            Call add_segment_names_to_all_columns(wkb_billing_grid.Sheets(i).Range("C3:" & ColumnLetter & "3"))
            
            'insert column headers
            Range("C3:" & ColumnLetter & "4").Copy
            
            wkb_template.Sheets(Sname).Activate
        
            'the following step adds headers to the effort section above the main table
            Cells(currSheetGrid.row_oncoreSegments, currSheetGrid.column_firstVisit).Select
            Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
            Application.CutCopyMode = False 'Clears Excel Cut/Copy
                            
            Set scheduleSourceRange = wkb_billing_grid.Sheets(i).Range("C5:" & ColumnLetter & billingGrid_lastRowAfterChildRowsRemoved)
            Set scheduleTargetRange = wkb_template.Worksheets(Sname).Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_firstVisit)
                        
            Call schedule_transfer(scheduleSourceRange, scheduleTargetRange)
            
            'budgetDetails_oncoreCommentsColumn = budgetDetails_oncoreCommentsColumn + numberOfVisits
            
            If j = 1 Then
                    
                'last, copy over billing grid comments to the budget
                wkb_billing_grid.Sheets(i).Activate
                Sheets(i).Select
                ColumnLetter1 = Split(Cells(1, billingGrid_lastColumn).Address, "$")(1)
                Range(ColumnLetter1 & "5:" & ColumnLetter1 & billingGrid_lastRowAfterChildRowsRemoved).Copy
                
                wkb_template.Sheets(Sname).Activate
                Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_onCoreComments).Select
                Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
                Application.CutCopyMode = False 'Clears Excel Cut/Copy
            
            End If
            
            Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_onCoreComments).ColumnWidth = 60
            
        End If
    Next
    
    'All Arm specific budget details sheets are now imported
    
   'connect invoices sheets to the global assumptions
    Application.ScreenUpdating = True
    Application.StatusBar = "Import in progress... updating Invoices"
    Application.ScreenUpdating = False
    
    'update Budget Summary sheet and connect it to data from arms
    Application.ScreenUpdating = True
    Application.StatusBar = "Import in progress... updating Budget Summary"
    Application.ScreenUpdating = False
    
    Call mdlBudgetSummary.SetupBudgetSummary(wkb_template, _
                                                Sponsor, _
                                                PI, _
                                                ProtocolNo, _
                                                ContractNo, _
                                                CalendarVersion, _
                                                ShortTitle)
     
'    For i = sheetInsertionPlaceIndex + 1 To sheetInsertionPlaceIndex + j
'        Sname = wkb_template.Sheets(i).Name
'
'
'    Next
    
    
    Application.ScreenUpdating = True
    Application.StatusBar = "Import in progress... finishing"
    Application.ScreenUpdating = False

    'VK 14Mar25 We decided against protecting "Arm" sheets
    'Protect sheets
    'For i = sheetInsertionPlaceIndex + 1 To sheetInsertionPlaceIndex + j
    '    Call protect_sheet(wkb_template.Worksheets(i))
    'Next
    
    'VK 26Apr23 - no longer protecting "Invoices_Procedures" sheet
    'Call protect_sheet(wkb_template.Worksheets("Invoices_Procedures"))
    'VK 14Mar25 - no longer protecting "Invoices_Procedures" sheet
    'Call protect_sheet(wkb_template.Worksheets("Invoices_Administrative"))
    Call protect_sheet(wkb_template.Worksheets("Budget Summary"))
    
    
    Application.DisplayAlerts = False
        
    'move "Bundled Rates" sheet and open "Budget Summary" sheet
    'wkb_template.Sheets("Budget Summary").Activate
    'Sheets("Bundled Rates").Move after:=ActiveSheet
    wkb_template.Sheets("Budget Summary").Activate

'    Call delete_sheets(wkb_template)
    Call save_file(wkb_template, GetLocalPath(wkb_billing_grid))

    wkb_billing_grid.Close
        
    'turn on calculation
    Application.Calculation = xlAutomatic
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    
    MsgBox ("Billing grid import for protocol " & ProtocolNo & " complete!"), vbInformation         'added sound to alert the user that import has finished
                                                                                                    
End Sub

Private Sub schedule_transfer(source_range As Range, target_range As Range)

    Dim myArray As Variant                                          'declare Array
    Dim UB_row_myArray As Integer                                   'number of rows (upper bound) in myArray
    Dim UB_column_myArray As Integer                                'number of columns (upper bound) in myArray
    Dim myArray_freq() As Variant                                   'Array to store frequency
    Dim myArray_color() As Variant                                  'Array to store cell background color
    Dim cValue As String
    Dim cValueLength As String
    Dim m, n As Integer
    
    Dim blank_color As Long
    Dim not_important_cell As Integer
    Dim not_important_cell_font_color As Long
    Dim important_cell As Integer
    'Dim important_cell_font_color As Long
    
    'Dim forms_color, central_lab_color As Long
    'forms_color = RGB(0, 255, 255)
    'central_lab_color = RGB(255, 153, 0)
    
    blank_color = RGB(217, 217, 217)
    not_important_cell = -2
    important_cell = -1
    'important_cell_font_color = RGB(0, 191, 255)
    not_important_cell_font_color = RGB(165, 165, 165)
        
    myArray = source_range 'copy values from Range to myArray
        
    UB_row_myArray = UBound(myArray, 1)                             '1 indicates the first dimension of myArray
    UB_column_myArray = UBound(myArray, 2)                          '2 indicates the second dimension of myArray
        
    'resize Dynamic Arrays
    ReDim myArray_freq(1 To UB_row_myArray, 1 To UB_column_myArray)
    ReDim myArray_color(1 To UB_row_myArray, 1 To UB_column_myArray)

    For m = 1 To UB_row_myArray                                     'loop through rows
        For n = 1 To UB_column_myArray                              'loop through columns

            cValue = myArray(m, n)
            cValueLength = Len(cValue)

            'case1: cell is empty
            'color tells the user that the cells was processed
            If cValueLength = 0 Then
               myArray_color(m, n) = blank_color

            'case2a: "R"
            ElseIf cValueLength = 1 And cValue Like "R" Then
                myArray_freq(m, n) = 1

            'case2b: "number*R"
            ElseIf cValueLength > 1 And cValue Like "#*R" Then
                myArray_freq(m, n) = CInt(Left(cValue, cValueLength - 1))

            'case3a: "R(F)"
            ElseIf cValueLength = 4 And cValue Like "R(F)" Then
                myArray_freq(m, n) = 1
                'myArray_color(m, n) = forms_color

           'case3b: "number*R(F)"
            ElseIf cValueLength > 4 And cValue Like "#*R(F)" Then
                myArray_freq(m, n) = CInt(Left(cValue, cValueLength - 4))
                'myArray_color(m, n) = forms_color

            'case4a: "R(CL)"
            ElseIf cValueLength = 5 And cValue Like "R(CL)" Then
                myArray_freq(m, n) = 1
                'myArray_color(m, n) = central_lab_color

            'case4b: "number*R(CL)"
            ElseIf cValueLength > 5 And cValue Like "#*R(CL)" Then
                myArray_freq(m, n) = CInt(Left(cValue, cValueLength - 5))
                'myArray_color(m, n) = central_lab_color
            
            'case 5: all that end in "S1" - [VK 7Dec2024]
            ElseIf cValue Like "*S1" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = important_cell

            'case 6: all that end in "S0" - [VK 7Dec2024]
            ElseIf cValue Like "*S0" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = important_cell

            'case 7: "N(NR)" - [VK 7Dec2024]
            ElseIf cValue Like "*N(NR)" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = important_cell

            'case 8: "N(NA)" - [VK 7Dec2024]
            ElseIf cValue Like "*N(NA)" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = not_important_cell

            'case 9: "N(NB)" - [VK 7Dec2024]
            ElseIf cValue Like "*N(NB)" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = not_important_cell

            'case 10: "N(NU)" - [VK 7Dec2024]
            ElseIf cValue Like "*N(NU)" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = not_important_cell

            'case 11: "N(WO)" - [VK 7Dec2024]
            ElseIf cValue Like "*N(WO)" Then
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = not_important_cell

            'case12: anything else
            Else
                myArray_freq(m, n) = cValue
                myArray_color(m, n) = not_important_cell

            'case5a: "S1"
            'ElseIf cValueLength = 2 And cValue Like "S1" Then
            '    myArray_freq(m, n) = "Routine Care"

            'case5b: "number*S1"
            'ElseIf cValueLength > 2 And cValue Like "#*S1" Then
            '    myArray_freq(m, n) = "Routine Care (x" & Left(cValue, cValueLength - 2) & ")"
                                
            'case6a: "N(NA)"
            'ElseIf cValueLength = 5 And cValue Like "N(NA)" Then
            '    myArray_freq(m, n) = "Bundled Service"
            
            'case6b: "number*N(NA)"
            'ElseIf cValueLength > 5 And cValue Like "#*N(NA)" Then
            '    myArray_freq(m, n) = "Bundled Service (x" & Left(cValue, cValueLength - 5) & ")"
                
            'case7a: "N(NB)"
            'ElseIf cValueLength = 5 And cValue Like "N(NB)" Then
            '    myArray_freq(m, n) = "Not Billable"
                
            'case7b: "number*N(NB)"
            'ElseIf cValueLength > 5 And cValue Like "#*N(NB)" Then
            '    myArray_freq(m, n) = "Not Billable (x" & Left(cValue, cValueLength - 5) & ")"
                
            'case8a: "N(NR)"
            'ElseIf cValueLength = 5 And cValue Like "N(NR)" Then
            '    myArray_freq(m, n) = "Not Part of the Research Study"
                
            'case8b: "number*N(NR)"
            'ElseIf cValueLength > 5 And cValue Like "#*N(NR)" Then
            '    myArray_freq(m, n) = "Not Part of the Research Study (x" & Left(cValue, cValueLength - 5) & ")"
                
            'case9a: "N(NU)"
            'ElseIf cValueLength = 5 And cValue Like "N(NU)" Then
            '    myArray_freq(m, n) = "Not used/performed at this visit"
                                
            'case9b: "number*N(NU)"
            'ElseIf cValueLength > 5 And cValue Like "#*N(NU)" Then
            '    myArray_freq(m, n) = "Not used/performed at this visit (x" & Left(cValue, cValueLength - 5) & ")"
                                
            'case10a: "N(WO)"
            'ElseIf cValueLength = 5 And cValue Like "N(WO)" Then
            '    myArray_freq(m, n) = "Write Off"

            'case10b: "N(WO)"
            'ElseIf cValueLength > 5 And cValue Like "#*N(WO)" Then
            '    myArray_freq(m, n) = "Write Off (x" & Left(cValue, cValueLength - 5) & ")"
            
            End If

        Next n
    Next m


    With target_range
    
        'copy values from myArray_freq to Range
        .Resize(UB_row_myArray, UB_column_myArray) = myArray_freq
                
        'loop through Array to add colors
        
        For m = 1 To UB_row_myArray                                                 'rows
            For n = 1 To UB_column_myArray                                          'columns
                If IsEmpty(myArray_color(m, n)) Then                                'modifications for for blank cells
                    .Offset(m - 1, n - 1).Interior.Color = xlNone
                ElseIf myArray_color(m, n) = not_important_cell Then                'modifications for cells that are not important
                    .Offset(m - 1, n - 1).Font.Color = not_important_cell_font_color
                ElseIf myArray_color(m, n) = important_cell Then                    'modifications for important cells
                    .Offset(m - 1, n - 1).Font.Bold = True
                    '.Offset(m - 1, n - 1).Font.Color = important_cell_font_color
                Else                                                                'fill color for all other cells
                    .Offset(m - 1, n - 1).Interior.Color = myArray_color(m, n)
                
                End If
            Next n
        Next m
        
    End With


End Sub


Private Sub save_file(wkb As Workbook, folderPath As String)

    Dim today As String
    Dim PILastName As String
    Dim fileName As String
    Dim prompt As String
    
    'this quarantees no errors at import even for cases like
    'PI = "" - a training environment case thas was discovered on 8Oct24
    If (InStr(PI, ",") - 1) > 0 Then
        PILastName = Left(PI, InStr(PI, ",") - 1)
    Else
        PILastName = PI
    End If

    'Defined string with today's date to be saved into filename
    today = Format(Date, "ddmmmyyyy") & "_" & Format(Time, "hhmm")
    
    'shorten Short Title for filename
    If Len(ShortTitle) > 0 Then
        ShortTitle = Left(ShortTitle, 20)
    End If
    
    'create a string for file name and remove any special characters
    fileName = "Internal_Budget_" & ProtocolNo & "_" & PILastName & "_" & ShortTitle & "_" & today
    fileName = clean_string(fileName)
    fileName = folderPath & "\" & fileName & ".xlsm"
    
    On Error GoTo SkipSave
        'Save the file
    wkb.SaveAs fileName:=fileName, FileFormat:=xlOpenXMLWorkbookMacroEnabled
    
    Exit Sub
SkipSave:
    
    prompt = "The proposed filename: " & fileName & " exceeds the maximum filename length limit set by your " & _
              "operating system. The file didn't save. Please save it with a shorter name in XLSM format before closing."
    MsgBox (prompt)

End Sub

'[VK 12July2023] the following function is an adopted function from https://stackoverflow.com/questions/24356993/removing-special-characters-vba-excel
Private Function clean_string(str As String)
    Dim regEx As Object
    Dim strPattern As String: strPattern = "[^a-zA-Z0-9\-]" 'The regex pattern to find special characters
    Dim strReplace As String: strReplace = "_" 'The replacement for the special characters
    Set regEx = CreateObject("vbscript.regexp") 'Initialize the regex object
    
    ' Configure the regex object
    With regEx
        .Global = True
        .MultiLine = True
        .IgnoreCase = False
        .Pattern = strPattern
    End With
    
    ' Perform the regex replacement
    clean_string = regEx.Replace(str, strReplace)
    
End Function

Private Sub delete_sheets(wkb As Workbook)
    wkb.Sheets("Arm_Template").Delete
    wkb.Sheets("Start").Delete
End Sub

Private Sub get_protocol_info(wkb_billing_grid As Workbook)
    'set billing grid specific variables
    With wkb_billing_grid.Sheets("Protocol Information")
        ProtocolNo = Right(.Range("B1").Value, Len(.Range("B1").Value) - 14)
        PI = Right(.Range("B2").Value, Len(.Range("B2").Value) - 4)
        CalendarVersion = Right(.Range("A4").Value, Len(.Range("A4").Value) - 18)
        Sponsor = Right(.Range("C1").Value, Len(.Range("C1").Value) - 9)
        ContractNo = Right(.Range("A1").Value, Len(.Range("A1").Value) - 14)
        
        If Len(.Range("A3").Value) = 12 Then
            ShortTitle = ""
        Else
            ShortTitle = Right(.Range("A3").Value, Len(.Range("A3").Value) - 13)
        End If
    End With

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
        .Cells(destination_sheet_cur_row, destination_first_column).Formula = "=concat(" & Chr(34) & Right(arm_sheet_name, Len(arm_sheet_name) - 15) & Chr(34) & "," & Chr(34) & " - " & Chr(34) & ", " _
                                                                            & wkb.Sheets(arm_sheet_name).Cells(arm_name_row, arm_name_col).Address(external:=True) & ")"
        
        'pull per patient costs from arm
        .Cells(destination_sheet_cur_row, destination_first_column + 1).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row, source_grand_arm_totals_column).Address(external:=True)
        .Cells(destination_sheet_cur_row, destination_first_column + 2).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 1, source_grand_arm_totals_column).Address(external:=True)
        
        .Cells(destination_sheet_cur_row, destination_first_column + 3).Formula = "=" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 1).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
                                                                & "+" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 2).Address(RowAbsolute:=False, ColumnAbsolute:=False)
        
        .Cells(destination_sheet_cur_row, destination_first_column + 4).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 3, source_grand_arm_totals_column).Address(external:=True)
        .Cells(destination_sheet_cur_row, destination_first_column + 5).Formula = "=" & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 4, source_grand_arm_totals_column).Address(external:=True)
        
        .Cells(destination_sheet_cur_row, destination_first_column + 6).Formula = "=" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 3).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
                                                                & "+" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 4).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
                                                                & "+" _
                                                                & Cells(destination_sheet_cur_row, destination_first_column + 5).Address(RowAbsolute:=False, ColumnAbsolute:=False)
            
        'pull BCH OAK costs from arm
        .Cells(destination_sheet_cur_row, destination_first_column + 14).Formula = "=" _
                                                                & "SUM(" _
                                                                & wkb.Sheets(arm_sheet_name).Range(wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row, source_bch_portion_arm_totals_column), _
                                                                                                    wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 1, source_bch_portion_arm_totals_column)).Address(external:=True) _
                                                                & ")*" & destination_number_of_participants_cell
        
        
        .Cells(destination_sheet_cur_row, destination_first_column + 15).Formula = "=" _
                                                                & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 3, source_bch_portion_arm_totals_column).Address(external:=True) _
                                                                & " * " & destination_number_of_participants_cell
                                                                
        .Cells(destination_sheet_cur_row, destination_first_column + 16).Formula = "=" _
                                                                & wkb.Sheets(arm_sheet_name).Cells(source_totals_first_row + 4, source_bch_portion_arm_totals_column).Address(external:=True) _
                                                                & " * " & destination_number_of_participants_cell
                                                                
        .Cells(destination_sheet_cur_row, destination_first_column + 17).Formula = "=" _
                                                                & "sum(" & Cells(destination_sheet_cur_row, destination_first_column + 14).Address(RowAbsolute:=False, ColumnAbsolute:=False) _
                                                                & ":" & Cells(destination_sheet_cur_row, destination_first_column + 16).Address(RowAbsolute:=False, ColumnAbsolute:=False) & ")"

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
        .Cells(destination_sheet_cur_row, 2).Formula = "=" & Cells(arm_name_row, 2).Address(RowAbsolute:=True, ColumnAbsolute:=True)
                
        'add roles and rates
        '=CONCAT("Total PI Effort, hours | ", DOLLAR('Arm_Template'!$AJ$22),"/hr")
        '=CONCAT("Total CRC Effort, hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
        '=CONCAT("of Total CRC Effort Directly Budgeted, hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
        '=CONCAT("of Total CRC Effort Indirectly Budgeted (Budget Surplus/Deficit), hours | ", DOLLAR('Arm_Template'!$AJ$23),"/hr")
        '=CONCAT("Total NP/Research Nurse Effort, hours | ", DOLLAR('Arm_Template'!$AJ$24),"/hr")
        '=CONCAT("Total PPM Effort, hours, | ", DOLLAR('Arm_Template'!$AJ$25),"/hr")
        '=CONCAT("Total Lead CRC Effort, hours | ", DOLLAR('Arm_Template'!$AJ$26),"/hr")
        '=CONCAT("Total Post Award Effort, hours | ", DOLLAR('Arm_Template'!$AJ$27),"/hr")
        
        .Cells(destination_sheet_cur_row + 1, 2).Formula = "=CONCAT(" & Chr(34) & "Total PI Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
        
        .Cells(destination_sheet_cur_row + 2, 2).Formula = "=CONCAT(" & Chr(34) & "Total CRC Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
        
        .Cells(destination_sheet_cur_row + 3, 2).Formula = "=CONCAT(" & Chr(34) & "of Total CRC Effort Directly Budgeted, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"
        
        .Cells(destination_sheet_cur_row + 4, 2).Formula = "=CONCAT(" & Chr(34) & "of Total CRC Effort Indirectly Budgeted (Budget Surplus/Deficit), hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 1, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 5, 2).Formula = "=CONCAT(" & Chr(34) & "Total NP/Research Nurse Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 2, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 6, 2).Formula = "=CONCAT(" & Chr(34) & "Total PPM Effort, hours, | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 3, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 7, 2).Formula = "=CONCAT(" & Chr(34) & "Total Lead CRC Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 4, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        .Cells(destination_sheet_cur_row + 8, 2).Formula = "=CONCAT(" & Chr(34) & "Total Post Award Effort, hours | " & Chr(34) & ", DOLLAR('" & arm_sheet_name & "'!" _
            & Cells(first_inflated_rate_row + 5, inflated_rate_col).Address(RowAbsolute:=True, ColumnAbsolute:=False) & ")," & Chr(34) & "/hr" & Chr(34) & ")"

        
        'pull Study Team's effort from arm sheet - effort per arm per patient
        .Cells(destination_sheet_cur_row + 1, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 2, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 1, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 3, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 2, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 4, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 3, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 5, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 4, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 6, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 5, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 7, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 6, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 8, 3).Formula = "='" & arm_sheet_name & "'!" & Cells(arm_first_total_effort_row + 7, arm_first_total_effort_col).Address(RowAbsolute:=True, ColumnAbsolute:=False)
        
        'link number of patients for arm to number of patients listed in the "per arm budget summary" section
        .Cells(destination_sheet_cur_row + 1, 4).Formula = "=" & Cells(arm_name_row, 9).Address(RowAbsolute:=True, ColumnAbsolute:=True)
        
        'calculate total Study Team's effort for arm - effort per arm for all patients
        .Cells(destination_sheet_cur_row + 1, 5).Formula = "=" & Cells(destination_sheet_cur_row + 1, 4).Address & "*" & Cells(destination_sheet_cur_row + 1, 3).Address(RowAbsolute:=False, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 1, 5).Copy
        .Range(.Cells(destination_sheet_cur_row + 2, 5), .Cells(destination_sheet_cur_row + 8, 5)).PasteSpecial xlPasteFormulas
        Application.CutCopyMode = False 'Clears Excel Cut/Copy

        'calculate total Study Team's effort for arm - effort per arm for all patients
        .Cells(destination_sheet_cur_row + 1, 8).Formula = "=" & Cells(destination_sheet_cur_row + 1, 7).Address & "*" & Cells(destination_sheet_cur_row + 1, 6).Address(RowAbsolute:=False, ColumnAbsolute:=False)
        .Cells(destination_sheet_cur_row + 1, 8).Copy
        .Range(.Cells(destination_sheet_cur_row + 2, 8), .Cells(destination_sheet_cur_row + 8, 8)).PasteSpecial xlPasteFormulas
        Application.CutCopyMode = False 'Clears Excel Cut/Copy
    End With
End Sub

'this function deletes child rows from arms on the billing grid
Private Sub delete_child_rows(currSheet As Worksheet, firstRow As Integer, lastRow As Integer)

    Dim R       As Integer
    Dim Text    As String

    With currSheet
        For R = firstRow To lastRow
            Text = Trim(.Cells(R, 1).Value)
            If Left(Text, 1) = "-" Then
                .Range("A" & R).EntireRow.Delete
                R = R - 1
            End If
        Next
    End With

End Sub

'this function removes footnotes from cells of a provided range
Private Sub remove_footnotes(userRange As Range)

    Dim currCell                As Range
    Dim textLengthCounter       As Integer
    Dim writeValueFlag          As Boolean

    writeValueFlag = False
    
    For Each currCell In userRange
        If currCell.Value <> "" Then
            textLengthCounter = Len(currCell.Value)
                Do While textLengthCounter > 0 And currCell.Characters(textLengthCounter, 1).Font.Superscript = True
                    textLengthCounter = textLengthCounter - 1
                    writeValueFlag = True
                Loop
            If writeValueFlag Then
                currCell.Value = Left(currCell.Value, textLengthCounter)
                writeValueFlag = False
            End If
            
        End If
    Next

End Sub

Private Sub add_segment_names_to_all_columns(segmentsRange As Range)
'this function unmerges the cells and adds segment names to all empty cells

    Dim currCell, prevCell As Range
    Set prevCell = segmentsRange.Cells(1, 1)
    
    segmentsRange.UnMerge

    For Each currCell In segmentsRange
        If currCell.Value = "" Then
            currCell.Value = prevCell.Value
        End If
        Set prevCell = currCell
    Next


End Sub

'this function trims/removes spaces leading to or after text in cells
Private Sub trim_procedure_descriptons(userRange As Range)

    Dim currCell                As Range
    
    For Each currCell In userRange
        currCell.Value = Application.WorksheetFunction.Trim(Application.WorksheetFunction.Clean(currCell.Value))
    Next

End Sub

Private Sub protect_sheet(ws As Worksheet)

    ws.Protect _
            DrawingObjects:=False, _
            Contents:=True, _
            Scenarios:=False, _
            UserInterfaceOnly:=False, _
            AllowFormattingCells:=True, _
            AllowFormattingColumns:=True, _
            AllowFormattingRows:=True, _
            AllowInsertingColumns:=True, _
            AllowInsertingRows:=True, _
            AllowInsertingHyperlinks:=True, _
            AllowDeletingColumns:=True, _
            AllowDeletingRows:=True, _
            AllowSorting:=True, _
            AllowFiltering:=True, _
            AllowUsingPivotTables:=True

End Sub


' this sub sets workbook's AutoSave feature
Private Sub SetWorkbookAutoSave(wb As Workbook, ByVal EnableAutoSave As Boolean)
    On Error Resume Next
    If Val(Application.Version) > 15 Then
        wb.AutoSaveOn = EnableAutoSave
    End If
End Sub

' wb.Path might provide cloud path. This function corrects the issue
Private Function GetLocalPath(wb As Workbook) As String
    If Left(wb.Path, 8) = "https://" Then
        GetLocalPath = Environ("OneDriveCommercial") & _
            Replace(Mid(wb.Path, InStr(wb.Path, "/Documents/") + 10), "/", "\")
    Else
        GetLocalPath = wb.Path
    End If
End Function

Private Sub OpenBillingGrid()

    Dim source                 As String
    'Opening Source file from location
    'Logic updated to determine OS is Win or Mac then use appropriate method for select file dialogue
    If Not Application.OperatingSystem Like "*Mac*" Then
        ' Is Windows.
        source = Application.GetOpenFilename("Excel-files,*.xlsx", 1, "Select the Source file", "Open", False)
        If source = "False" Then Exit Sub
    Else
        ' Is a Mac and will test if running Excel 2011 or higher.
        If Val(Application.Version) > 16 Then
            source = Budget_macro_Select_File_Or_Files_Mac
            source = Replace(source, ":", "/")
            source = Replace(source, "Macintosh HD", "")
        ElseIf Val(Application.Version) > 14 Then
            source = Budget_macro_Select_File_Or_Files_Mac
        End If
    End If
    
    Workbooks.Open source

End Sub


