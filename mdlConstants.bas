Attribute VB_Name = "mdlConstants"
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

' sheet names
Public Const invAdminName As String = "INV_Admin"
Public Const invProceduresName As String = "INV_Procedures"
Public Const salaryCalcsName As String = "Salary Calculations"
Public Const budgetSummaryName As String = "Budget Summary"
Public Const bundledRatesName As String = "Bundled Rates"
Public Const armTemplateName As String = "Arm_Template"
Public Const startName As String = "Start"
Public Const backendName As String = "Backend"
Public Const templateFileName As String = "OCTA Internal Budget Template*"

' buttons that change captions
Public Const btnName_studyTeamView As String = "btnStudyTeamView"
Public Const btnName_sponsorLabels As String = "btnSponsorLabels"
Public Const btnName_procedureBasedEffort As String = "btnProcedureBasedEffort"
Public Const btnName_cptCodeCheck As String = "btnCptCodeCheck"
Public Const btnName_bdgtAnalysisRec As String = "btnBdgtAnalysisRec"
Public Const btnName_scratchPad As String = "btnScratchPad"
Public Const btnName_totalEffort As String = "btnTotalEffort"
Public Const btnName_btnNAFees As String = "btnNAFees"
Public Const btnName_btnIntrBdgtFee As String = "btnIntrBdgtFee"
Public Const btnName_btnNARows As String = "btnNARows"
Public Const btnName_btnRevCodeTable As String = "btnRevCodeTable"
Public Const btnName_btnCurrSheetCalcsOnly  As String = "btnCurrSheetCalcsOnly"

' buttons that don't change captions
Public Const btnName_btnMakeSheetDriver  As String = "btnMakeSheetDriver"
Public Const btnName_btnMakeSheetDependent  As String = "btnMakeSheetDependent"
Public Const btnName_btnUpdateCABillCmts  As String = "btnUpdateCABillCmts"
Public Const btnName_btnImportNewArm  As String = "btnImportNewArm"
Public Const btnName_btnUpdateCalendar  As String = "btnUpdateCalendar"
Public Const btnName_btnEvents  As String = "btnEvents"

' button captions - Show/On
Public Const btnShowMsg_studyTeamView As String = "Show Study Team View"
Public Const btnShowMsg_sponsorLabels As String = "Show Sponsor Labels"
Public Const btnShowMsg_procedureBasedEffort As String = "Show Effort Based Costs"
Public Const btnShowMsg_cptCodeCheck As String = "Show CPT Code Check"
Public Const btnShowMsg_bdgtAnalysisRec As String = "Show Budget Analysis and Recon"
Public Const btnShowMsg_scratchPad As String = "Show Scratch Pad"
Public Const btnShowMsg_totalEffort As String = "Show Total Effort"
Public Const btnOnMsg_btnCurrSheetCalcsOnly = "Calculate Current Sheet Only"
Public Const btnShowMsg_btnNAFees As String = "Show All Fees"
Public Const btnShowMsg_btnIntrBdgtFee As String = "Show Internal Admin Items"
Public Const btnShowMsg_btnNARows As String = "Show N/A Rows"
Public Const btnShowMsg_btnRevCodeTable As String = "Show Rev Code Table"
Public Const btnOnMsg_btnEvents = "Enable Events"

' button captions - Hide/Off
' can't add "& Chr(10) &" to a constant; InitializeConstants is a workaround
Public btnHideMsg_studyTeamView As String
Public Const btnHideMsg_sponsorLabels As String = "Hide Sponsor Labels"
Public Const btnHideMsg_procedureBasedEffort As String = "Hide Effort Based Costs"
Public Const btnHideMsg_cptCodeCheck As String = "Hide CPT Code Check"
Public Const btnHideMsg_bdgtAnalysisRec As String = "Reset/Hide Budget Analysis and Recon"
Public Const btnHideMsg_scratchPad As String = "Hide Scratch Pad"
Public Const btnHideMsg_totalEffort As String = "Hide Total Effort"
Public Const btnOffMsg_btnCurrSheetCalcsOnly = "Calculate All Sheets"
Public Const btnHideMsg_btnNAFees As String = "Hide N/A Fees"
Public Const btnHideMsg_btnIntrBdgtFee As String = "Hide Internal Admin Items"
Public Const btnHideMsg_btnNARows As String = "Hide N/A Rows"
Public Const btnHideMsg_btnRevCodeTable As String = "Hide Rev Code Table"
Public Const btnOffMsg_btnEvents = "Disable Events"

Public Sub InitializeConstants()
    btnHideMsg_studyTeamView = "Unhide All" & vbLf & "(Reset View)"
End Sub
