VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmDataUploadUtility"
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

'Const cstrServerName As String = "inpyuga41628\sqlexpress2014"
'Const cstrDatabaseName As String = "AK_ShallowLakes_20200110"
Const cstrServerName As String = "inpyugamsvm01\nuna"
Const cstrDatabaseName As String = "AK_ShallowLakes"
Const cstrDestinationTableName As String = "dbo.tblWaterChemistry"
 
'Const strServerName As String = "inpyugamsvm01\nuna"
'Const strDatabaseName As String = "ak_shallowlakes"

Private Sub cboSourceTableName_GotFocus()
    modUtility.EmptyComboBox Me.cboSourceTableName
    modUtility.ListTables Me.cboSourceTableName
End Sub

Private Sub cmdUploadSourceToDestination_Click()
    Dim strSourceTableName As String
    Dim strDestTableName As String
    Dim strServerName As String
    Dim strDatabaseName As String

    strSourceTableName = Nz(Me.cboSourceTableName)
    strDestTableName = Nz(Me.txtDestinationTableName)
    strServerName = Nz(Me.txtServerName)
    strDatabaseName = Nz(Me.txtDatabaseName)
    
    If strServerName = "" Then
        MsgBox "A server name is required.", vbInformation, "Transform utility help"
        GoTo ExitSub
    ElseIf strDatabaseName = "" Then
        MsgBox "A database name is required.", vbInformation, "Transform utility help"
        GoTo ExitSub
    ElseIf strSourceTableName = "" Then
        MsgBox "A source table name is required.", vbInformation, "Transform utility help"
        GoTo ExitSub
    End If
    DoCmd.Hourglass True
    
    Dim intMsg As Integer
    intMsg = MsgBox("Attempt to upload table '" & Me.cboSourceTableName & "'" & vbCrLf & _
                    "to table '" & Me.txtDestinationTableName & "' in database" & vbCrLf & _
                    "'" & Me.txtDatabaseName & "' on server '" & Me.txtServerName & "'?" & vbCrLf & vbCrLf & _
                    "To continue, click 'Yes'. To exit, click 'No'." & vbCrLf & vbCrLf & _
                    "If the attempt to upload this table fails, you will get an" & vbCrLf & _
                    "error message, and the upload will be rolled back.", vbYesNo, "Transform utility help")
    
    If intMsg = vbNo Then
        GoTo ExitSub
    End If
    
    'modSQL.InsertDataIntoDatabase strServerName, strDatabaseName, strSourceTableName, strDestTableName

ExitSub:
    DoCmd.Hourglass False
    Exit Sub

End Sub

Private Sub Form_Open(Cancel As Integer)
    modUtility.EmptyComboBox Me.cboSourceTableName
    modUtility.ListTables Me.cboSourceTableName
    Me.txtServerName = cstrServerName
    Me.txtDatabaseName = cstrDatabaseName
    Me.txtDestinationTableName = cstrDestinationTableName
End Sub
