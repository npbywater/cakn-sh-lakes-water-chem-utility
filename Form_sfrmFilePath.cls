VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_sfrmFilePath"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' License: Public Domain
' ******************************

Private gSubFormName As String 'Set by the parent form on the Open event.

Public Property Let SubFormName(strFormName As String)
    gSubFormName = strFormName
End Property

Public Property Get SubFormName() As String
    SubFormName = gSubFormName
End Property

Private Sub cmdClearFilePath_Click()
    Me.txtFilePath = Null
End Sub

Private Sub cmdSelectFilePath_Click()
        Me.txtFilePath = modFileUtility.SelectFilePath(txt)
End Sub
