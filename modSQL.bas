Attribute VB_Name = "modSQL"
Option Compare Database
Option Explicit

' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: Public Domain
' ******************************

' CreateTable
Public Sub CreateTable(dbTarget As DAO.Database, strTableName As String)
    Dim db As DAO.Database
    Dim tblNewTable As DAO.TableDef
    Dim rstXref As DAO.Recordset
    Dim strSQL As String
    Dim strPrefixName As String
    Dim strTColumnName As String
    Dim strTColumnType As String
    Dim strTColumnSize As String

    Set tblNewTable = dbTarget.CreateTableDef(strTableName)
    
    Set db = Access.CurrentDb

    strTColumnName = "target_column_name"
    strTColumnType = "column_type"
    strTColumnSize = "column_size"

    strSQL = "SELECT * " & _
        "FROM sys_schema_xref WHERE " & strTColumnName & " IS NOT NULL " & _
        "ORDER BY target_column_order"

    Set rstXref = db.OpenRecordset(strSQL)
    
    ' Create empty table.
    While Not rstXref.EOF
        Dim strTargetTableColumnName As String
        Dim intFldType As Integer
        Dim lngFldSize As Long
        
        strTargetTableColumnName = rstXref.Fields(strTColumnName).Value
        intFldType = rstXref.Fields(strTColumnType).Value
        lngFldSize = rstXref.Fields(strTColumnSize).Value
        
        Dim fldNew As DAO.Field
        Set fldNew = tblNewTable.CreateField(strTargetTableColumnName, intFldType, lngFldSize)

        tblNewTable.Fields.Append fldNew
        
        rstXref.MoveNext
        
        Set fldNew = Nothing
    Wend
    
    dbTarget.TableDefs.Append tblNewTable
    
    Set tblNewTable = Nothing
    rstXref.Close
    Set rstXref = Nothing
    Set db = Nothing
    
End Sub

' InsertIntoDatabase
Public Sub InsertIntoDatabase(connTarget As ADODB.Connection, rstSourceTable As DAO.Recordset, rstTargetTable As ADODB.Recordset)
  
    On Error GoTo ErrorHandler
    
    connTarget.BeginTrans
        SourceTableToTargetTable rstSourceTable, rstTargetTable
    connTarget.CommitTrans
    
ExitSub:
    Exit Sub
    
ErrorHandler:
    Select Case Err.Number
        Case Else
            connTarget.RollbackTrans

            MsgBox "Error #: " & Err.Number & vbCrLf & _
                   "Description: " & Err.Description
            Resume ExitSub
    End Select
End Sub

' SourceTableToTargetTable
Public Sub SourceTableToTargetTable(rstSourceTable As DAO.Recordset, rstTargetTable As ADODB.Recordset)
    Dim fld As DAO.Field
    
    Dim i As Integer
    While Not rstSourceTable.EOF
        rstTargetTable.AddNew
        For Each fld In rstSourceTable.Fields
            If HasField(rstTargetTable, fld.Name) Then
                rstTargetTable.Fields(fld.Name).Value = fld.Value
                i = i + 1
                Debug.Print "count: " & i
            End If
        Next
        rstTargetTable.Update
        rstSourceTable.MoveNext
    Wend
End Sub

' HasField
Public Function HasField(rst As Object, fldName As String) As Boolean
    Dim var As Variant
    On Error GoTo ErrorHandler
    
    HasField = False
    var = rst.Fields(fldName).Value
    HasField = True
    
ExitFunciton:
    Exit Function
    
ErrorHandler:
    Select Case Err.Number
        ' Item not found in this collection.
        Case 3265
            Resume ExitFunciton
    End Select
    
End Function

' HasTable
Public Function HasTable(db As DAO.Database, tblName As String) As Boolean
    Dim var As Variant
    On Error GoTo ErrorHandler
    
    HasTable = False
    var = db.TableDefs(tblName)
    HasTable = True
    
ExitFunciton:
    Exit Function
    
ErrorHandler:
    Select Case Err.Number
        ' Item not found in this collection.
        Case 3265
            Resume ExitFunciton
    End Select
    
End Function

' PoplulateTargetTable
Public Sub PoplulateTargetTable(strSourceTableName As String, strTargetTableName As String)
    Dim db As DAO.Database
    Dim rstSource As DAO.Recordset
    Dim rstTarget As DAO.Recordset
    
    Set db = Access.CurrentDb
    
    Set rstSource = db.OpenRecordset(strSourceTableName)
    Set rstTarget = db.OpenRecordset(strTargetTableName)
    
    While Not rstSource.EOF
        Dim fldT As DAO.Field
        rstTarget.AddNew
        
        For Each fldT In rstTarget.Fields
            Dim varSourceColumnName As Variant
            Dim varTargetColumnValue As Variant
            varSourceColumnName = TargetToSource(fldT.Name)
            
            If Not IsNull(varSourceColumnName) Then
                If HasField(rstSource, Nz(varSourceColumnName)) Then
                    ' Replace zero-length string (" ") and Null with Null.
                    If Len(Trim(rstSource.Fields(varSourceColumnName).Value)) = 0 Then
                        rstTarget.Fields(fldT.Name) = Null
                    Else
                        varTargetColumnValue = Trim(rstSource.Fields(varSourceColumnName).Value)
                        If Not IsNull(varTargetColumnValue) Then
                            rstTarget.Fields(fldT.Name) = varTargetColumnValue
                        End If
                    End If
                End If
            End If
        Next
        
        rstTarget.Update
        rstSource.MoveNext
    Wend
    
    rstSource.Close
    Set rstSource = Nothing
    rstTarget.Close
    Set rstTarget = Nothing
    Set db = Nothing
    
End Sub

' TargetToSource
Public Function TargetToSource(varTarget As String) As Variant
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim strSQL As String
    
    strSQL = "SELECT source_column_name " & _
             "FROM sys_schema_xref " & _
             "WHERE target_column_name = '" & varTarget & "'" & _
             "  AND target_column_name IS NOT NULL"
        
    Set db = Access.CurrentDb
    
    Set rst = db.OpenRecordset(strSQL)
    
    If Not rst.EOF Then
        TargetToSource = rst.Fields("source_column_name").Value
    Else
        TargetToSource = Null
    End If
    
    rst.Close
    Set rst = Nothing
    Set db = Nothing
        
End Function

' SourceToTarget
Public Function SourceToTarget(strSource As String) As Variant
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim strSQL As String
    
    strSQL = "SELECT target_column_name " & _
             "FROM sys_schema_xref " & _
             "WHERE source_column_name = '" & strSource & "'" & _
             "  AND source_column_name IS NOT NULL"
        
    Set db = Access.CurrentDb
    
    Set rst = db.OpenRecordset(strSQL)
    
    If Not rst.EOF Then
        SourceToTarget = rst.Fields("target_column_name").Value
    Else
        SourceToTarget = Null
    End If
    
    rst.Close
    Set rst = Nothing
    Set db = Nothing
        
End Function


' InsertDataIntoDatabase
Public Sub InsertDataIntoDatabase(strServerName As String, strDatabaseName As String, strSourceTableName As String, strDestTableName As String)
    Dim connServer As ADODB.Connection
    Dim connClient As ADODB.Connection
    Dim db As DAO.Database
    Dim rstSource As DAO.Recordset
    Dim rstTarget As ADODB.Recordset
    
    Set db = Access.CurrentDb
    
    Set connServer = modConnection.OpenServerConnection(strServerName, strDatabaseName)
    
    Set rstSource = db.OpenRecordset(strSourceTableName)
    Set rstTarget = New ADODB.Recordset
    rstTarget.LockType = adLockOptimistic
    rstTarget.CursorType = adOpenKeyset
    rstTarget.CursorLocation = adUseClient
    
    rstTarget.Open strDestTableName, connServer
    
    modSQL.InsertIntoDatabase connServer, rstSource, rstTarget
    
    rstSource.Close
    Set rstSource = Nothing
    Set rstTarget = Nothing
    
    connServer.Close
    Set connServer = Nothing
    Set connClient = Nothing
    
ExitSub:
    Exit Sub

ErrorHandler:
    Select Case Err.Number
        Case -2147467259
            Dim strError As String
            strError = "The server or database name have not been specified correctly." & vbCrLf & vbCrLf & _
                       "Error description:" & vbCrLf & _
                       Err.Description
            MsgBox strError, vbInformation, "Tree core help"
        Case Else
            Debug.Print Err.Number
            MsgBox "Error #: " & Err.Number & vbCrLf & _
                   "Description: " & Err.Description
            Resume ExitSub
    End Select
    
End Sub

