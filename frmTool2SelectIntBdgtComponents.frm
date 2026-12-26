VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTool2SelectIntBdgtComponents 
   Caption         =   "Select Internal Budget Components | One Arm at a Time"
   ClientHeight    =   6255
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15120
   OleObjectBlob   =   "frmTool2SelectIntBdgtComponents.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmTool2SelectIntBdgtComponents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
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

Private isIgnoreChange As Boolean
Private isInitialLoadFlag As Boolean

Public Property Get IgnoreCboChange() As Boolean
    IgnoreCboChange = isIgnoreChange
End Property

Public Property Let IgnoreCboChange(ByVal value As Boolean)
    isIgnoreChange = value
End Property

Public Property Get IsInitialLoad() As Boolean
    IsInitialLoad = isInitialLoadFlag
End Property

Public Property Let IsInitialLoad(ByVal value As Boolean)
    isInitialLoadFlag = value
End Property

Private Sub UserForm_Initialize()
    Dim wb As Workbook
    
    Me.IgnoreCboChange = True
    Me.cboFileName.Clear
    
    For Each wb In Application.Workbooks
'        If wb.FullName <> ThisWorkbook.FullName Then
            Me.cboFileName.AddItem wb.name
'        End If
    Next wb
    Me.IgnoreCboChange = False
    
    ' Adjust font sizes
    Me.cboFileName.Font.Size = 11
    Me.cboSheetName.Font.Size = 11
    Me.tbxProceduresRange.Font.Size = 11
    Me.tbxVisitsRange.Font.Size = 11
End Sub

Private Sub cboFileName_Change()
    If Me.IgnoreCboChange Then Exit Sub
    If Me.cboFileName.value = "" Then Exit Sub

    Dim wb As Workbook
    Set wb = Workbooks(Me.cboFileName.value)
    
    ' 1. Hide the form if visible so Windows releases focus from the previous workbook
    If Me.Visible Then Me.hide
    
    ' 2. Bring the selected workbook window to the front
    BringWorkbookToFront wb
    
    ' 3. Populate sheet dropdown from the selected workbook
    Me.LoadCboSheetNamesAndPickActive wb
    
    ' 4. Reposition and re-show centered over wb (unless LoadDefaults is still populating)
    If Not Me.IsInitialLoad Then
        CenterOverWorkbook wb
        Me.Show
    End If
End Sub

Public Sub LoadCboSheetNamesAndPickActive(Optional ByVal targetWb As Workbook)
    Dim wsh As Worksheet
    Dim wb As Workbook
    
    If targetWb Is Nothing Then
        If Me.cboFileName.value = "" Then Exit Sub
        Set wb = Workbooks(Me.cboFileName.value)
    Else
        Set wb = targetWb
    End If
    
    Me.IgnoreCboChange = True
    Me.cboSheetName.Clear
    
    For Each wsh In wb.Worksheets
        Me.cboSheetName.AddItem wsh.name
    Next wsh
    
    Me.cboSheetName.value = wb.ActiveSheet.name
    Me.IgnoreCboChange = False
    
    Me.tbxProceduresRange.value = ""
    Me.tbxVisitsRange.value = ""
End Sub

Private Sub cboSheetName_Change()
    If Me.IgnoreCboChange Then Exit Sub
    If Me.cboFileName.value = "" Or Me.cboSheetName.value = "" Then Exit Sub
    
    Dim wb As Workbook
    Set wb = Workbooks(Me.cboFileName.value)
    
    wb.Activate
    wb.Worksheets(Me.cboSheetName.value).Activate
    
    Me.tbxProceduresRange.value = ""
    Me.tbxVisitsRange.value = ""
End Sub

Private Sub btnSelectProceduresRng_Click()
    Dim wb As Workbook
    Set wb = Workbooks(Me.cboFileName.value)
    
    Me.hide
    Me.tbxProceduresRange.value = GetSelectedRangeAddress(False, True)
    CenterOverWorkbook wb
    Me.Show
End Sub

Private Sub btnSelectVisitsRng_Click()
    Dim wb As Workbook
    Set wb = Workbooks(Me.cboFileName.value)
    
    Me.hide
    Me.tbxVisitsRange.value = GetSelectedRangeAddress(True, False)
    CenterOverWorkbook wb
    Me.Show
End Sub

Private Sub btnSubmit_Click()
    If Me.cboFileName.value <> "" And Me.cboSheetName.value <> "" And _
       Me.tbxProceduresRange.value <> "" And Me.tbxVisitsRange.value <> "" Then
    
        Call tool2_main.WriteComponentsToExcel(Me.cboFileName.value, _
                                               Me.cboSheetName.value, _
                                               Me.tbxProceduresRange.value, _
                                               Me.tbxVisitsRange.value, _
                                               Not Me.cboFileName.Enabled)
        Unload Me
    End If
End Sub

Private Sub btnExit_Click()
    tool2_main.AbortSelectingRanges
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        tool2_main.AbortSelectingRanges
        Unload Me
    End If
End Sub

Private Sub tbxProceduresRange_Change()
    CheckIfReady
End Sub

Private Sub tbxVisitsRange_Change()
    CheckIfReady
End Sub

Public Sub SetComboBoxStates(ByVal areDisabled As Boolean)
    Dim areEnabled As Boolean
    areEnabled = Not areDisabled
    
    Me.cboFileName.Enabled = areEnabled
    Me.cboSheetName.Enabled = areEnabled
End Sub

Public Sub CenterOverWorkbook(ByVal wb As Workbook)
    BringWorkbookToFront wb
    
    Me.StartUpPosition = 0 ' Manual positioning
    If Not wb Is Nothing Then
        If wb.Windows.Count > 0 Then
            Me.Left = Application.Left + (Application.Width - Me.Width) / 2
            Me.Top = Application.Top + (Application.Height - Me.Height) / 2
        End If
    End If
End Sub

Private Sub BringWorkbookToFront(ByVal wb As Workbook)
    If wb Is Nothing Then Exit Sub
    
    Dim prevWb As Workbook
    Set prevWb = ActiveWorkbook
    
    If wb.Windows.Count > 0 Then
        With wb.Windows(1)
            .Visible = True
            If .WindowState = xlMinimized Then .WindowState = xlNormal
            .Activate
        End With
        wb.Activate
        
        ' If another workbook was covering it, minimize that previous window
        If Not prevWb Is Nothing Then
            If prevWb.name <> wb.name And prevWb.Windows.Count > 0 Then
                prevWb.Windows(1).WindowState = xlMinimized
            End If
        End If
        DoEvents
    End If
End Sub

Private Function GetSelectedRangeAddress(ByVal intersectWithFirstRow As Boolean, ByVal intersectWithFirstColumn As Boolean) As String
    Dim rng As Range
    
    On Error Resume Next
    Set rng = Application.InputBox("Select a range", "Range Selection", Type:=8)
    On Error GoTo 0
    
    If Not rng Is Nothing Then
        If rng.Worksheet.Parent.name = Me.cboFileName.value And rng.Worksheet.name = Me.cboSheetName.value Then
            If intersectWithFirstRow Then
                Set rng = Application.Intersect(rng, rng.Cells(1, 1).EntireRow)
            ElseIf intersectWithFirstColumn Then
                Set rng = Application.Intersect(rng, rng.Cells(1, 1).entireColumn)
            End If
            
            GetSelectedRangeAddress = rng.Address(False, False)
        Else
            GetSelectedRangeAddress = ""
        End If
    Else
        GetSelectedRangeAddress = ""
    End If
End Function

Private Sub CheckIfReady()
    Me.btnSubmit.Enabled = (Len(Me.tbxProceduresRange.Text) > 0 And Len(Me.tbxVisitsRange.Text) > 0)
End Sub

