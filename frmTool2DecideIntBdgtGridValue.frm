VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTool2DecideIntBdgtGridValue 
   Caption         =   "Please Confirm"
   ClientHeight    =   3945
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7905
   OleObjectBlob   =   "frmTool2DecideIntBdgtGridValue.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmTool2DecideIntBdgtGridValue"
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

Public UserResponse As String

Private Sub cmdUpdate_Click()
    UserResponse = "update"
    Me.hide
End Sub

Private Sub cmdKeep_Click()
    UserResponse = "keep"
    Me.hide
End Sub

Private Sub cmdExit_Click()
    UserResponse = ""
    Me.hide
End Sub
