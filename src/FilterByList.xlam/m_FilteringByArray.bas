Attribute VB_Name = "m_FilteringByArray"
Option Explicit

Public Sub FilterByList_()
    f_FilterTool.Show vbModeless
End Sub

Public Sub FilterByList_R(ByVal control As IRibbonControl)
    f_FilterTool.Show vbModeless
End Sub

Public Sub FilterByList(ByVal inputText As String)
    Dim targetCell As Range
    Set targetCell = ActiveCell

    f_FilterTool.SelectedFile.Caption = targetCell.Worksheet.Parent.Name
    If Len(inputText) = 0 Then
        f_FilterTool.DisplayResult "Enter values to filter."
        MsgBox "The input box is empty."
        Exit Sub
    End If

    Dim filterRange As Range
    Set filterRange = GetFilterRange(targetCell)
    If filterRange Is Nothing Then
        f_FilterTool.DisplayResult "AutoFilter is not enabled."
        MsgBox "AutoFilter is not enabled."
        Exit Sub
    End If

    Dim filterService As c_FilteringByArray
    Set filterService = New c_FilteringByArray
    filterService.FilteringByRange filterRange, inputText, targetCell
End Sub

Private Function GetFilterRange(ByVal targetCell As Range) As Range
    Dim targetTable As ListObject
    Set targetTable = targetCell.ListObject
    If Not targetTable Is Nothing Then
        If targetTable.ShowAutoFilter Then Set GetFilterRange = targetTable.AutoFilter.Range
    ElseIf targetCell.Worksheet.AutoFilterMode Then
        Set GetFilterRange = targetCell.Worksheet.AutoFilter.Range
    End If
End Function
