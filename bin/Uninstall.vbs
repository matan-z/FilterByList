Option Explicit
Dim excel, addin, found
If MsgBox("Uninstall Filter by List? Close Excel before continuing.", vbYesNo + vbQuestion, "Filter by List") <> vbYes Then WScript.Quit
On Error Resume Next
Set excel = CreateObject("Excel.Application")
If Err.Number <> 0 Then
  MsgBox "Could not start Excel: " & Err.Description, vbExclamation
  WScript.Quit 1
End If
excel.DisplayAlerts = False
excel.Workbooks.Add
If Err.Number <> 0 Then
  MsgBox "Could not create a workbook for add-in removal: " & Err.Description, vbExclamation
  excel.Quit
  WScript.Quit 1
End If
found = False
For Each addin In excel.AddIns
  If LCase(addin.Name) = "filterbylist.xlam" Then
    addin.Installed = False
    found = True
    Exit For
  End If
Next
If Err.Number <> 0 Then
  MsgBox "Could not unregister the add-in: " & Err.Description, vbExclamation
  excel.Quit
  WScript.Quit 1
End If
excel.Quit
If found Then
  MsgBox "Filter by List has been unregistered. The add-in file was not deleted.", vbInformation
Else
  MsgBox "Filter by List was not found in Excel's add-in list.", vbInformation
End If
