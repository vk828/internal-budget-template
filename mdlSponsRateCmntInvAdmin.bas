Attribute VB_Name = "mdlSponsRateCmntInvAdmin"
Option Explicit

Sub ClearAndAddComment(target As Range)

    Dim grid As New clsGridInvAdmin
    Dim oldThreaded As CommentThreaded
    Dim newCommentText As String
    Dim minRow As Integer, maxRow As Integer
    Dim sponsorRateFormula As String, budgetRate As Variant
    Dim targetColumn As Integer, targetRow As Integer
    Dim sponsorRateRng As Range
    
    grid.MapSheet target.Parent
    
    ' Exit instantly if multiple cells are changed at once
    If target.CountLarge > 1 Then Exit Sub
    
    ' Exit if either bounding row labels cannot be found
    If grid.row_start = 0 Or grid.row_end = 0 Then Exit Sub
    
    ' Determine the upper and lower row boundaries
    If grid.row_start < grid.row_end Then
        minRow = grid.row_start + 1
        maxRow = grid.row_end - 1
    Else
        minRow = grid.row_end - 1
        maxRow = grid.row_start + 1
    End If
    
    ' Check Row Range: Exit if the edited cell is outside the boundaries
    targetRow = target.Row
    If targetRow < minRow Or targetRow > maxRow Then Exit Sub
    
    ' Exit if target is not the sponsor rate column
    'OR
    ' if there is no sponsor rate <> "" and the target is outside of cells that may change the cost
    targetColumn = target.Column
    Set sponsorRateRng = target.Parent.Cells(targetRow, grid.column_sponsorRate)
    If targetColumn <> grid.column_sponsorRate Then
        If sponsorRateRng.Value = "" Then
            Exit Sub
            ElseIf targetColumn < grid.column_sponsorFee Or targetColumn > grid.column_costWoInflation Then Exit Sub
        End If
    End If
        
    ' Check if a legacy or threaded comment already exists and delete it to avoid errors
    On Error Resume Next
    If Not sponsorRateRng.Comment Is Nothing Then sponsorRateRng.Comment.Delete
    If Not sponsorRateRng.CommentThreaded Is Nothing Then sponsorRateRng.CommentThreaded.Delete
    On Error GoTo 0
    
    ' Apply the modern threaded comment if value <> ""
    If sponsorRateRng.Value <> "" Then
        sponsorRateFormula = sponsorRateRng.Formula2
        
        ' Clear out any errors from previous lines before setting the trap
        Err.Clear
        
        On Error GoTo CleanExit
        Application.EnableEvents = False
        Application.ScreenUpdating = False
        
        sponsorRateRng.Value = ""
        sponsorRateRng.Parent.Calculate
        budgetRate = sponsorRateRng.Parent.Cells(targetRow, grid.column_budgetRate).Value
        sponsorRateRng.Formula2 = sponsorRateFormula

CleanExit:
        Application.EnableEvents = True
        Application.ScreenUpdating = True
                
        ' Only add the comment if we exited cleanly and have a budgetRate
        If Err.Number = 0 Then
            If IsNumeric(budgetRate) And Not IsError(budgetRate) Then
                budgetRate = Format(budgetRate, "$#,##0.00")
            End If
            newCommentText = "Effort Based Cost w/ Inflation or Recharge Rate: " & budgetRate
            sponsorRateRng.AddCommentThreaded newCommentText
        End If
    End If

End Sub

