VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmFileAndDirectoryPaths"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: Public Domain
' ******************************
Private gSourceSubform As Form_sfrmFilePath
Private gTargetDirectorySubform As Form_sfrmDirectory

Public Property Set SourceSubform(sfrm As Form_sfrmFilePath)
    Set gSourceSubform = sfrm
End Property

Public Property Get SourceSubform() As Form_sfrmFilePath
    Set SourceSubform = gSourceSubform
End Property

Public Property Set TargetDirectorySubform(sfrm As Form_sfrmDirectory)
    Set gTargetDirectorySubform = sfrm
End Property

Public Property Get TargetDirectorySubform() As Form_sfrmDirectory
    Set TargetDirectorySubform = gTargetDirectorySubform
End Property

Private Sub cmdMapLabColumnsToNPSColumns_Click()
    Dim strSourceFilePath As String
    Dim strTargetDirPath As String
    Dim strTargetFilePath As String
    Dim strTargetFileName As String
    Dim fso As Scripting.FileSystemObject
    Set fso = New Scripting.FileSystemObject
    
    strSourceFilePath = Nz(Me.SourceSubform.txtFilePath)
    strTargetDirPath = Nz(Me.TargetDirectorySubform.txtDirectoryPath)
    
    If strSourceFilePath = "" Then
        MsgBox "Source file path required.", vbInformation, "Transform utility help"
        GoTo ExitSub
    ElseIf strTargetDirPath = "" Then
        MsgBox "Target directory path required.", vbInformation, "Transform utility help"
        GoTo ExitSub
    End If
    
    modParser.StringToArray modParser.OpenFile(strSourceFilePath)

    strTargetFileName = "lab_to_nps_" & modUtility.DateTimeToString(FILE_TYPE) & ".txt"
    strTargetFilePath = fso.BuildPath(strTargetDirPath, strTargetFileName)
    Debug.Print strTargetFilePath
    modParser.WriteArrayToFile strTargetFilePath
    
    Set fso = Nothing

    MsgBox "Finished!", vbInformation, "Transform utility help"
    
ExitSub:
    Exit Sub
End Sub

Private Sub Form_Open(Cancel As Integer)
    Set Me.SourceSubform = Me.Controls("sfrmSource").Form
    Me.SourceSubform.SubFormName = "sfrmSource"
    Set Me.TargetDirectorySubform = Me.Controls("sfrmTargetDirectory").Form
    Me.TargetDirectorySubform.SubFormName = "sfrmTargetDirectory"
    
    Dim lbl As Access.Label
    
    Set lbl = Me.SourceSubform.lblFilePathType
    lbl.Caption = "Source:"
    Set lbl = Me.SourceSubform.lblFilePath
    lbl.Caption = "Text file path:"
  
    Set lbl = Me.TargetDirectorySubform.lblDirectoryType
    lbl.Caption = "Target:"
    Set lbl = Me.TargetDirectorySubform.lblDirectoryPath
    lbl.Caption = "Directory path for output. " & _
    "Output file automatically named. " & _
    "For example: 'lab_to_nps_2020-06-29T19.47.19.txt'."
    
    Set lbl = Nothing

End Sub
