Attribute VB_Name = "mdlTest"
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

Sub TestMakeActiveSheetDriver()
    Call mdlDriver.MakeSheetDriver(ActiveSheet)
End Sub

