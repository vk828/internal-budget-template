Attribute VB_Name = "mdlInitialImport"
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

    InitialImport
    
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

Sub InitialImport()
'main routine to import billing grid
    
    Dim wasAutoSaveOn As Boolean
    wasAutoSaveOn = True 'if the file is stored on OneDrive or Sharepoint, this will force to turn autosave on after the macro runs
    
    Dim billingGrid_lastRowWithChildRows As Integer
    Dim billingGrid_lastRowAfterChildRowsRemoved As Integer
    Dim billingGrid_lastColumn As Long
    Dim wkb_template As Workbook                                'Template
    Dim wkb_billing_grid As Workbook                            'Billing Grid
    Dim Sname As String
    Dim firstArmSname As String                                 'name of the first arm; arm where procedures are priced
    Dim cur_sheet As Worksheet
    Dim ColumnLetter As String
    Dim wsDriver As Worksheet
    Dim wsDependent As Worksheet
    Dim numberOfProcedures As Integer
    Dim numberOfVisits As Integer
    Dim currSheetGrid As New clsGrid
    Dim budgetDetails_lastProcedureRow As Integer
    Dim budgetDetails_oncoreSegmentsRow As Integer
    Dim budgetDetails_oncoreVisitsRow As Integer
    Dim buddetDetails_piAdminHrsRow As Integer
    Dim budgetDetails_numberOfDefaultProcedureRows As Integer
    Dim sheetInsertionPlaceIndex As Integer                     'sheet index is used as a starting point for inserting arm sheets
     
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
    
    Application.StatusBar = "Starting import... "
    
    ' 1. Optimization Stage: Turn off background processes
    Utilities.TurnOffBackground
    
    On Error GoTo ErrorHandler ' Prevents Excel from locking up if your code crashes
    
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
    
    If Not Utilities.TryOpenBillingGrid Then GoTo CleanExit
    
    Call SetWorkbookAutoSave(ActiveWorkbook, False) 'turn off autosave
    
    Set wkb_billing_grid = ActiveWorkbook
    
    sheetInsertionPlaceIndex = wkb_template.Sheets(invProceduresName).index
    
    Call get_protocol_info(wkb_billing_grid)
    
    'Loop through all arm-specific billing grids, ignoring other sheets
    j = 0
    For i = 1 To Sheets.Count
        wkb_billing_grid.Sheets(i).Activate
        Set cur_sheet = ActiveWorkbook.Worksheets(i)
        If Not cur_sheet.name Like "CA_generat*" _
        And Not cur_sheet.name Like "Protocol Information" _
        And Not cur_sheet.name Like "Billing Designation Legend" _
        And Not cur_sheet.name Like "Footnote Legend" _
        And Not cur_sheet.name Like "QCT Checklist" Then
            j = j + 1
          
            armName = cur_sheet.name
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
                Sheets(i).Columns("B:C").Insert Shift:=xlToRight
                billingGrid_lastRowWithChildRows = Utilities.FindLastRow(Sheets(i).Columns(1))
    
                'Extracting Event Code (88------) from Child rows of Procedures
                Sheets(i).Select
                Range("B5").formula = "=IFERROR(LEFT(IF(FIND(""(88"",TRIM(R[1]C[-1])),RIGHT(TRIM(R[1]C[-1]),9),""""),8),"""")"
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
                    .value = .value
                End With

                'Delete Child Rows
                Call delete_child_rows(Sheets(i), 5, billingGrid_lastRowWithChildRows)
                
                'Delete '(INV)' rows
                Call delete_inv_rows(Sheets(i), 5, Utilities.FindLastRow(Sheets(i).Columns(1)))
                
                'Lookup CPT Code from Event Code in Common Procedures sheet of Template
                Sheets(i).Select
                billingGrid_lastRowAfterChildRowsRemoved = Utilities.FindLastRow(Sheets(i).Columns(1))
                
                'number of procedures that are listed on the Billing Grid
                numberOfProcedures = billingGrid_lastRowAfterChildRowsRemoved - 4
                
                For r2 = 5 To billingGrid_lastRowAfterChildRowsRemoved
                    Range("C" & r2).value = Application.IfError(Application. _
                    VLookup(Sheets(i).Range("B" & r2), wkb_template.Sheets("Common Procedures").Range("G:L"), 3, False), "")
                Next
                
                With Sheets(i)
                    .Columns("B:B").Delete
                    billingGrid_lastColumn = .Cells(2, .Columns.Count).End(xlToLeft).column
                End With
                
                'Remove Footnotes from procedure names, visit headers, and visit grid
                Call Utilities.RemoveFootnotes(ActiveSheet.Range(Cells(4, 1), Cells(billingGrid_lastRowAfterChildRowsRemoved, billingGrid_lastColumn - 1)).Cells)
            
                'trim procedure descriptions to remove potential leading space characters
                Call Utilities.TrimProcedureDescriptons(ActiveSheet.Range(Cells(5, 1), Cells(billingGrid_lastRowAfterChildRowsRemoved, 1)))
            Else
                
                'insert a column to match the structure of the first arm
                Sheets(i).Columns("B:B").Insert Shift:=xlToRight
                billingGrid_lastRowWithChildRows = Utilities.FindLastRow(Sheets(i).Columns(1))
                                
                'Delete Child Rows
                Call delete_child_rows(Sheets(i), 5, billingGrid_lastRowWithChildRows)
                
                'Delete '(INV)' rows
                Call delete_inv_rows(Sheets(i), 5, Utilities.FindLastRow(Sheets(i).Columns(1)))
                                
                With Sheets(i)
                    billingGrid_lastRowAfterChildRowsRemoved = Utilities.FindLastRow(.Columns(1))
                    billingGrid_lastColumn = .Cells(2, .Columns.Count).End(xlToLeft).column
                    
                    'copy/paste procedure descriptions from the first arm to avoid removing footnotes
                    With wkb_billing_grid.Sheets(billingGrid_firstArmSheetNumber)
                        .Range(.Cells(5, 1), .Cells(billingGrid_lastRowAfterChildRowsRemoved, 1)).Copy
                    End With
                    .Cells(5, 1).PasteSpecial
                    Application.CutCopyMode = False 'Clears Excel Cut/Copy
                
                    'Remove Footnotes from visit headers, and visit grid
                    Call Utilities.RemoveFootnotes(.Range(.Cells(4, 3), .Cells(billingGrid_lastRowAfterChildRowsRemoved, billingGrid_lastColumn - 1)).Cells)
                End With
                
            End If
            
            numberOfVisits = billingGrid_lastColumn - 3
                                    
            'Add Budget Details sheet to the template
            wkb_template.Activate
            wkb_template.Sheets(armTemplateName).Activate
            ActiveSheet.Copy after:=Worksheets(sheetInsertionPlaceIndex + j - 1)
            
            Set ws_currBudgetDetails = ActiveSheet
            ws_currBudgetDetails.name = Left("Arm_" & armName, 31)
            Sname = ws_currBudgetDetails.name
            
            'map grid
            currSheetGrid.MapSheet ws_currBudgetDetails

            budgetDetails_numberOfDefaultProcedureRows = currSheetGrid.row_lastProcedurePlus1 - currSheetGrid.row_firstProcedure
            
            If j = 1 Then
                firstArmSname = Sname   'store first Arm name
                Call mdlDriver.UpdateArmNameDependentAndDriver(wkb_template.Sheets(Sname), wkb_billing_grid.Sheets(i).Cells(1, 1))
            Else
                Call mdlDependent.UpdateArmNameDependentAndDriver(wkb_template.Sheets(Sname), firstArmSname, wkb_billing_grid.Sheets(i).Cells(1, 1))
            End If
            
            
            'Insert rows & columns in Template & copy data from Source file
            
            'second, insert on budget enough rows/columns to fit procedures/visits
            Cells(currSheetGrid.row_firstProcedure, 1).Activate

            ActiveCell.EntireRow.Copy
            Range(ActiveCell.Offset(1, 0), ActiveCell.Offset((numberOfProcedures - 1), 0)).EntireRow.Insert Shift:=xlDown
            'clear labels in the first column except 'first procedure' and 'last procedure'
            Range(ActiveCell.Offset(1, 0), ActiveCell.Offset((numberOfProcedures - 1), 0)).Clear
            
            Cells(1, currSheetGrid.column_lastVisitPlus1 - 1).Activate
                        
            'insert columns
            ActiveCell.entireColumn.Copy
            
            If numberOfVisits > 1 Then
                Range(ActiveCell, ActiveCell.Offset(0, numberOfVisits - 2)).entireColumn.Insert Shift:=xlToRight
            End If
            
            'after rows and columns were inserted, update mapping
            currSheetGrid.MapSheet ws_currBudgetDetails
            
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
                .entireColumn.ColumnWidth = 40              ' changed from 60 to 40 per request from OCTA
                .WrapText = True
                'manual calculate
                Calculate
                '.EntireRow.AutoFit                         ' rows should not autofit
            End With
            
            'if this is the first arm, copy CPT Codes and add vlookup logic to "Arm_Template" and "Invoices_Procedures" worksheets
            If j = 1 Then
                               
                wkb_billing_grid.Sheets(i).Range("B5:B" & billingGrid_lastRowAfterChildRowsRemoved).Copy
                wkb_template.Sheets(Sname).Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_cptCode).PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
                Application.CutCopyMode = False 'Clears Excel Cut/Copy
                                
                Set wsDriver = wkb_template.Sheets(firstArmSname)
                Set wsDependent = wkb_template.Sheets(armTemplateName)
                
                Call mdlDriver.AddAuditFormula(wsDriver)
                
                Call mdlDependent.MakeSheetDependent(wsDriver, wsDependent)
                
                Call mdlInvProcedures.MakeSheetDependent(wsDriver)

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
        
            'the following step adds visit headers
            Cells(currSheetGrid.row_oncoreSegments, currSheetGrid.column_firstVisit).Select
            Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
            Application.CutCopyMode = False 'Clears Excel Cut/Copy
            
            'add fill color to headers for visits imported from oncore
            Selection.Resize(2, numberOfVisits).Interior.color = RGB(242, 242, 242)
                            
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
            
            Cells(currSheetGrid.row_firstProcedure, currSheetGrid.column_onCoreComments).ColumnWidth = 50
            
        End If
    Next
    
    'All Arm specific budget details sheets are now imported
        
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
    
    Application.ScreenUpdating = True
    Application.StatusBar = "Import in progress... finishing"
    Application.ScreenUpdating = False


    'Call protect_sheet(wkb_template.Worksheets(budgetSummaryName))
        
    'move "Bundled Rates" sheet and open "Budget Summary" sheet
    
    ManageSheets wkb_template
    wkb_template.Sheets(budgetSummaryName).Activate

    Call save_file(wkb_template, GetLocalPath(wkb_billing_grid))

    wkb_billing_grid.Close
    
    MsgBox ("Billing grid import for protocol " & ProtocolNo & " complete!"), vbInformation         'added sound to alert the user that import has finished
                                                                                                    
CleanExit:
    ' 2. Restoration Stage: Safely bring back default settings
    Utilities.TurnOnBackground
    Utilities.SetAutoSave True, wasAutoSaveOn
    
    Application.StatusBar = False
    Exit Sub

ErrorHandler:
    MsgBox "An error occurred: " & Err.Description, vbCritical, "Error"
    Resume CleanExit
                                                                                                    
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
    
    Dim blank_fill_color As Long
    Dim non_blank_fill_color As Long
    Dim not_important_cell As Integer
    Dim not_important_cell_font_color As Long
    Dim important_cell As Integer
    'Dim important_cell_font_color As Long
    
    'Dim forms_color, central_lab_color As Long
    'forms_color = RGB(0, 255, 255)
    'central_lab_color = RGB(255, 153, 0)
    
    blank_fill_color = RGB(217, 217, 217)
    non_blank_fill_color = xlNone
    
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
               myArray_color(m, n) = blank_fill_color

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
            
            End If

        Next n
    Next m


    With target_range
    
        'copy values from myArray_freq to Range
        .Resize(UB_row_myArray, UB_column_myArray) = myArray_freq
                
        'loop through Array to add colors
        
        For m = 1 To UB_row_myArray                                                     'rows
            For n = 1 To UB_column_myArray                                              'columns
            
                With .Offset(m - 1, n - 1)
                    If IsEmpty(myArray_color(m, n)) Then                                'modifications for for blank cells
                        .Interior.color = non_blank_fill_color
                    ElseIf myArray_color(m, n) = not_important_cell Then                'modifications for cells that are not important
                        .Font.color = not_important_cell_font_color
                        .Interior.color = non_blank_fill_color
                    ElseIf myArray_color(m, n) = important_cell Then                    'modifications for important cells
                        .Font.Bold = True
                        .Interior.color = non_blank_fill_color
                    Else                                                                'fill color for all other cells
                        .Interior.color = myArray_color(m, n)
                    End If
                End With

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

Private Sub ManageSheets(wkb As Workbook)
    MakeSheetDriver wkb.Sheets(armTemplateName)
    wkb.Sheets(armTemplateName).Visible = xlSheetVeryHidden
    wkb.Sheets(startName).Delete
End Sub

Private Sub get_protocol_info(wkb_billing_grid As Workbook)
    'set billing grid specific variables
    With wkb_billing_grid.Sheets("Protocol Information")
        ProtocolNo = Right(.Range("B1").value, Len(.Range("B1").value) - 14)
        PI = Right(.Range("B2").value, Len(.Range("B2").value) - 4)
        CalendarVersion = Right(.Range("A4").value, Len(.Range("A4").value) - 18)
        Sponsor = Right(.Range("C1").value, Len(.Range("C1").value) - 9)
        ContractNo = Right(.Range("A1").value, Len(.Range("A1").value) - 14)
        
        If Len(.Range("A3").value) = 12 Then
            ShortTitle = ""
        Else
            ShortTitle = Right(.Range("A3").value, Len(.Range("A3").value) - 13)
        End If

    End With

End Sub

'this function deletes child rows from arms on the billing grid
Private Sub delete_child_rows(currSheet As Worksheet, firstRow As Integer, lastRow As Integer)

    Dim R       As Integer
    Dim Text    As String

    With currSheet
        For R = firstRow To lastRow
            Text = Trim(.Cells(R, 1).value)
            If Left(Text, 1) = "-" Then
                .Range("A" & R).EntireRow.Delete
                R = R - 1
            End If
        Next
    End With

End Sub

'this function deletes all rows that have (inv) in the first column
Private Sub delete_inv_rows(currSheet As Worksheet, firstRow As Integer, lastRow As Integer)

    Dim i       As Integer
    Dim Text    As String

    For i = lastRow To firstRow Step -1

        With currSheet.Cells(i, 1)

            If InStr(1, .Value2, "(inv)", vbTextCompare) > 0 Then
                .EntireRow.Delete
            End If
        End With
    Next i

End Sub

Private Sub add_segment_names_to_all_columns(segmentsRange As Range)
'this function unmerges the cells and adds segment names to all empty cells

    Dim currCell, prevCell As Range
    Set prevCell = segmentsRange.Cells(1, 1)
    
    segmentsRange.UnMerge

    For Each currCell In segmentsRange
        If currCell.value = "" Then
            currCell.value = prevCell.value
        End If
        Set prevCell = currCell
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


