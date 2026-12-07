VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "c_FilteringByArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub FilteringByRange(ByVal filterRange As Range, ByVal inputText As String, ByVal targetCell As Range)
    Dim fieldIndex As Long
    fieldIndex = targetCell.Column - filterRange.Column + 1
    If fieldIndex < 1 Or fieldIndex > filterRange.Columns.Count Then
        f_FilterTool.DisplayResult "The selected cell is outside the filter range."
        MsgBox "The selected cell is outside the filter range." & vbLf & _
            "Select a cell in the column to filter and try again."
        Exit Sub
    End If

    Dim values As Variant
    values = NormalizeValues(inputText)
    If UBound(values) < 0 Then
        f_FilterTool.DisplayResult "Enter values to filter."
        MsgBox "The input box is empty."
        Exit Sub
    End If

    f_FilterTool.TextBox1.Value = Join(values, vbLf)
    ApplyFilter filterRange, fieldIndex, values
End Sub

Public Function NormalizeValues(ByVal inputText As String) As Variant
    Dim lines As Variant
    lines = Split(Replace(inputText, vbCr, ""), vbLf)
    Dim uniqueValues As Object
    Set uniqueValues = CreateObject("Scripting.Dictionary")
    Dim line As Variant
    Dim value As String
    For Each line In lines
        value = TrimSpaces(CStr(line))
        If Len(value) > 0 Then uniqueValues(value) = True
    Next line
    NormalizeValues = uniqueValues.Keys
End Function

Private Function TrimSpaces(ByVal value As String) As String
    Do While Len(value) > 0
        Select Case Left$(value, 1)
            Case " ", "　", vbTab: value = Mid$(value, 2)
            Case Else: Exit Do
        End Select
    Loop
    Do While Len(value) > 0
        Select Case Right$(value, 1)
            Case " ", "　", vbTab: value = Left$(value, Len(value) - 1)
            Case Else: Exit Do
        End Select
    Loop
    TrimSpaces = value
End Function

Private Sub ApplyFilter(ByVal filterRange As Range, ByVal fieldIndex As Long, ByVal values As Variant)
    filterRange.AutoFilter Field:=fieldIndex, Criteria1:=Array(values), Operator:=xlFilterValues
    If VisibleDataRows(filterRange) = 0 Then
        f_FilterTool.DisplayResult "No matching rows are visible. The filter was cleared."
        MsgBox "No matching rows are visible. The filter will be cleared."
        filterRange.AutoFilter Field:=fieldIndex
        Exit Sub
    End If
    ReportMatches filterRange, fieldIndex, values
End Sub

Private Function VisibleDataRows(ByVal filterRange As Range) As Long
    If filterRange.Rows.Count <= 1 Then Exit Function
    Dim dataCells As Range
    Set dataCells = filterRange.Columns(1).Offset(1, 0).Resize(filterRange.Rows.Count - 1)
    If dataCells.Cells.Count = 1 Then
        If Not dataCells.EntireRow.Hidden Then VisibleDataRows = 1
        Exit Function
    End If
    On Error Resume Next
    VisibleDataRows = dataCells.SpecialCells(xlCellTypeVisible).Count
    On Error GoTo 0
End Function

Private Sub ReportMatches(ByVal filterRange As Range, ByVal fieldIndex As Long, ByVal values As Variant)
    Dim existingValues As Object
    Set existingValues = CreateObject("Scripting.Dictionary")
    existingValues.CompareMode = vbTextCompare
    Dim cell As Range
    If filterRange.Rows.Count > 1 Then
        For Each cell In filterRange.Columns(fieldIndex).Offset(1, 0).Resize(filterRange.Rows.Count - 1).Cells
            existingValues(cell.Text) = True
            If Not IsError(cell.Value) Then existingValues(CStr(cell.Value)) = True
        Next cell
    End If

    Dim foundText As String
    Dim missingText As String
    Dim details As String
    Dim foundCount As Long
    Dim index As Long
    For index = LBound(values) To UBound(values)
        If existingValues.Exists(CStr(values(index))) Then
            foundText = foundText & values(index) & vbCrLf
            details = details & index + 1 & vbTab & "OK" & vbTab & values(index) & vbCrLf
            foundCount = foundCount + 1
        Else
            missingText = missingText & values(index) & vbCrLf
            details = details & index + 1 & vbTab & "X" & vbTab & values(index) & vbCrLf
        End If
    Next index

    Dim resultText As String
    If Len(missingText) = 0 Then
        resultText = foundCount & " values found."
    Else
        resultText = "Missing" & vbCrLf & missingText & vbCrLf & _
            "=====================" & vbCrLf & "Found" & vbCrLf & foundText & vbCrLf & _
            "=====================" & vbCrLf & details
    End If
    f_FilterTool.DisplayResult resultText
    If f_FilterTool.OpenResultInNotepad Then ShowResultInNotepad resultText
End Sub

Private Sub ShowResultInNotepad(ByVal resultText As String)
    Dim filePath As String
    filePath = WriteResultFile(resultText)
    Shell "notepad.exe """ & filePath & """", vbNormalFocus
End Sub

Public Function WriteResultFile(ByVal resultText As String) As String
    Dim filePath As String
    filePath = Environ$("TEMP") & "\FilterByList_Result_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText resultText
    stream.SaveToFile filePath, 2
    stream.Close
    WriteResultFile = filePath
End Function
