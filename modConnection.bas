Attribute VB_Name = "modConnection"
Option Compare Database
Option Explicit

' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: Public Domain
' ******************************

Public gConnection As ADODB.Connection

Public Function OpenServerConnection(strServer As String, strDatabase As String) As ADODB.Connection
    Dim conn As ADODB.Connection
    Set conn = New ADODB.Connection
    
    ' Note: We need to use provider SQLNCLI11, instead of the .adp dedicated connection,
    '         which uses provider SQLOLEDB.
    '       The provider allows us to return a much larger output
    '         from a VARCHAR(MAX) stored procedure OUTPUT parameter.
    '       The provider SQLOLEDB appears to limit the size of the VARCHAR(MAX)
    '         output to 8000 bytes, or 4000 bytes for the NVARCHAR(MAX).
    conn.ConnectionString = "Provider=MSOLEDBSQL;" & _
                            "Data Source=" & strServer & ";" & _
                            "Initial Catalog=" & strDatabase & ";" & _
                            "Integrated Security=SSPI"
    conn.Open
    Set OpenServerConnection = conn

End Function

Public Sub CloseDatabaseConnection()
    If IsConnected(gConnection) Then
        If gConnection.State = adStateOpen Then
            gConnection.Close
        End If
    End If
End Sub

Public Function IsConnected(conn As ADODB.Connection) As Boolean
    IsConnected = False
    If Not conn Is Nothing Then
        IsConnected = True
    End If
End Function

Public Function OpenOLEDBAccessDatabase() As ADODB.Connection
    Dim conn As ADODB.Connection
    Set conn = New ADODB.Connection
    
    conn.ConnectionString = "Data Source=J:\Monitoring\Water_Quality_Macroinvert\Field_Data\2018\YSI_Profiles\SondeDeployments\sonde_deployment.accdb;Data Provider=Microsoft.ACE.OLEDB.16.0"

    conn.Open
    
    Set OpenOLEDBAccessDatabase = conn
End Function
    

