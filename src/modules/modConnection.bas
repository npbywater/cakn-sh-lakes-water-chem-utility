Attribute VB_Name = "modConnection"
Option Compare Database
Option Explicit

' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: The Unlicense (Public Domain)
' ******************************

Public Function OpenServerConnection(strServer As String, strDatabase As String) As ADODB.Connection
    Dim conn As ADODB.Connection
    Set conn = New ADODB.Connection

    ' Note: We need to use provider SQLNCLI11, instead of the .adp dedicated connection,
    '         which uses provider SQLOLEDB.
    '       The provider allows us to return a much larger output
    '         from a VARCHAR(MAX) stored procedure OUTPUT parameter.
    '       The provider SQLOLEDB appears to limit the size of the VARCHAR(MAX)
    '         output to 8000 bytes, or 4000 bytes for the NVARCHAR(MAX).
    conn.ConnectionString = "Provider=MSOLEDBSQL19;" & _
                            "Server=" & strServer & ";" & _
                            "Database=" & strDatabase & ";" & _
                            "Integrated Security=SSPI;" & _
                            "DataTypeCompatibility=80;" & _
                            "Use Encryption for Data=False;"
    conn.Open
    Set OpenServerConnection = conn

End Function
