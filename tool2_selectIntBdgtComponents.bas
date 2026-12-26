Attribute VB_Name = "tool2_selectIntBdgtComponents"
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

Sub SelectIntBdgtComponents(ByVal toolSheet As Worksheet, _
                                        ByVal column_ibComponents As Integer, _
                                        ByVal row_workbookName As Integer, _
                                        ByVal row_sheetName As Integer, _
                                        ByVal row_proceduresRange As Integer, _
                                        ByVal row_visitNamesRange As Integer, _
                                        ByVal areWbAndShNamesDisabled As Boolean)

    Dim currUf As frmTool2SelectIntBdgtComponents
    Dim wkb As Workbook
    Dim sh As Worksheet
    Dim isDefaultWorkbookValid As Boolean
    Dim isDefaultWorksheetValid As Boolean
    Dim areDefaultRangesValid As Boolean
    
    Dim wkbNameStr As String
    Dim shNameStr As String
    Dim proceduresRngStr As String
    Dim visitsRngStr As String
    
    Dim launchWin As Window
    Dim prevLaunchWinState As XlWindowState
    
    Set currUf = New frmTool2SelectIntBdgtComponents
    currUf.IsInitialLoad = True
    Load currUf
    currUf.SetComboBoxStates areWbAndShNamesDisabled
    
    With toolSheet
        If areWbAndShNamesDisabled Then
            wkbNameStr = toolSheet.Parent.name
            shNameStr = toolSheet.name
        Else
            wkbNameStr = .Cells(row_workbookName, column_ibComponents).value
            shNameStr = .Cells(row_sheetName, column_ibComponents).value
        End If
        
        proceduresRngStr = .Cells(row_proceduresRange, column_ibComponents).value
        visitsRngStr = .Cells(row_visitNamesRange, column_ibComponents).value
    End With
    
    ' Check that workbook is open, sheet exists, and ranges are valid
    If tool2_utilities.IsWorkbookOpen(wkbNameStr) Then
        Set wkb = Workbooks(wkbNameStr)
        isDefaultWorkbookValid = True
        
        If tool2_utilities.IsSheetFound(wkb, shNameStr) Then
            Set sh = wkb.Worksheets(shNameStr)
            isDefaultWorksheetValid = True
            
            If tool2_utilities.IsRangeStringValid(sh, proceduresRngStr) And _
               tool2_utilities.IsRangeStringValid(sh, visitsRngStr) Then
                areDefaultRangesValid = True
            End If
        End If
    End If

    ' Load default strings if valid; otherwise pick the first open workbook
    If isDefaultWorkbookValid Then
        currUf.cboFileName.value = wkbNameStr
        
        If isDefaultWorksheetValid Then
            currUf.cboSheetName.value = shNameStr
            If areDefaultRangesValid Then
                currUf.tbxProceduresRange.value = proceduresRngStr
                currUf.tbxVisitsRange.value = visitsRngStr
            End If
        End If
    Else
        If currUf.cboFileName.ListCount > 0 Then
            currUf.cboFileName.ListIndex = 0
            Set wkb = Workbooks(currUf.cboFileName.value)
        End If
    End If
    
    ' Bring target workbook to front and calculate centered coordinates
    currUf.IsInitialLoad = False
    currUf.CenterOverWorkbook wkb
    
    ' Minimize launching tool window (if different from target) so target workbook is visible behind form
    If Not wkb Is Nothing Then
        If toolSheet.Parent.name <> wkb.name And toolSheet.Parent.Windows.Count > 0 Then
            Set launchWin = toolSheet.Parent.Windows(1)
            prevLaunchWinState = launchWin.WindowState
            launchWin.WindowState = xlMinimized
        End If
    End If
    
    ' Display the form
    currUf.Show
    
    ' Restore launching tool window to its original state after form closes
    If Not launchWin Is Nothing Then
        launchWin.WindowState = prevLaunchWinState
        launchWin.Activate
    End If
    
    Set currUf = Nothing
End Sub

