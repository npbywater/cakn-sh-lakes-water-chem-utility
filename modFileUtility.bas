Attribute VB_Name = "modFileUtility"
Option Compare Database
Option Explicit

' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: Public Domain
' ******************************

Enum FileType
    csv
    ACCDB
    XLSX
    txt
End Enum

' SelectRootDirectory
Public Function SelectRootDirectory() As String
    On Error GoTo ErrorHandler
    
    Dim fd As Office.FileDialog
    Dim strPath As String
    
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    
    fd.AllowMultiSelect = False
    
    If fd.Show = -1 Then
        If fd.SelectedItems.Count = 1 Then
            strPath = Nz(fd.SelectedItems(1))
            SelectRootDirectory = strPath & "\"
        End If
    End If
    
    Set fd = Nothing

ExitSub:
    Exit Function
    
ErrorHandler:
    Select Case Err.Number
        Case Else
            MsgBox "Error #: " & Err.Number & vbCrLf & _
                   "Description: " & Err.Description, vbInformation, "Passerine Export Information"
    End Select
    Resume ExitSub

End Function

' SelectRootDirectory
Public Function SelectFilePath(ft As FileType) As String
    On Error GoTo ErrorHandler
    
    Dim fd As Office.FileDialog
    Dim strPath As String
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    fd.AllowMultiSelect = False
    
    fd.Filters.Clear

    If ft = ACCDB Then
        fd.Filters.Add "database files", "*.accdb"
    ElseIf ft = csv Then
        fd.Filters.Add "comma delimited files", "*.csv"
    ElseIf ft = XLSX Then
        fd.Filters.Add "excel files", "*.xslx"
    ElseIf ft = txt Then
        fd.Filters.Add "text files", "*.txt"
    End If
    
    If fd.Show = -1 Then
        If fd.SelectedItems.Count = 1 Then
            strPath = Nz(fd.SelectedItems(1))
            SelectFilePath = strPath
        End If
    End If
    
    Set fd = Nothing

ExitSub:
    Exit Function
    
ErrorHandler:
    Select Case Err.Number
        Case Else
            MsgBox "Error #: " & Err.Number & vbCrLf & _
                   "Description: " & Err.Description, vbInformation, "Passerine Export Information"
    End Select
    Resume ExitSub

End Function

