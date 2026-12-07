Option Explicit
Dim fso, shell, excel, addin, source, target, folder
If MsgBox("Install Filter by List? Close Excel before continuing.", vbYesNo + vbQuestion, "Filter by List") <> vbYes Then WScript.Quit
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
source = fso.BuildPath(fso.GetParentFolderName(WScript.ScriptFullName), "FilterByList.xlam")
If Not fso.FileExists(source) Then
  MsgBox "The add-in file was not found: " & source, vbExclamation
  WScript.Quit 1
End If
folder = shell.ExpandEnvironmentStrings("%APPDATA%") & "\Microsoft\AddIns"
If Not fso.FolderExists(folder) Then fso.CreateFolder folder
target = fso.BuildPath(folder, "FilterByList.xlam")
On Error Resume Next
fso.CopyFile source, target, True
If Err.Number <> 0 Then
  MsgBox "Could not copy the add-in: " & Err.Description, vbExclamation
  WScript.Quit 1
End If
Set excel = CreateObject("Excel.Application")
If Err.Number <> 0 Then
  MsgBox "Could not start Excel: " & Err.Description, vbExclamation
  WScript.Quit 1
End If
excel.DisplayAlerts = False
excel.Workbooks.Add
If Err.Number <> 0 Then
  MsgBox "Could not create a workbook for add-in registration: " & Err.Description, vbExclamation
  excel.Quit
  WScript.Quit 1
End If
Set addin = excel.AddIns.Add(target, True)
If Err.Number <> 0 Then
  MsgBox "Could not register the add-in: " & Err.Description, vbExclamation
  excel.Quit
  WScript.Quit 1
End If
addin.Installed = True
If Err.Number <> 0 Then
  MsgBox "Could not enable the add-in: " & Err.Description, vbExclamation
  excel.Quit
  WScript.Quit 1
End If
excel.Quit
MsgBox "Filter by List has been installed.", vbInformation
