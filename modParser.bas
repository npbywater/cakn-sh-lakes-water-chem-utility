Attribute VB_Name = "modParser"
Option Compare Database
Option Explicit

' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: Public Domain
' ******************************

Public gNext As String

Type ColumnXRef
    LabName As String
    NPSName As String
End Type

Public varArray() As ColumnXRef
Public varColumns As Variant

Public Function NextColumn(i As Integer) As String
    If i + 1 <= UBound(varColumns) Then
        NextColumn = varColumns(i + 1)
    End If
End Function

Public Function PreviousColumn(i As Integer) As String
    If i - 1 >= LBound(varArray) Then
        PreviousColumn = varArray(i - 1).NPSName
    End If
End Function

Public Sub StringToArray(strColumns As String)
    Dim varLabColumnName As Variant
    
    Dim dict As Scripting.Dictionary
    Set dict = New Dictionary

    varColumns = Split(strColumns, vbTab)

    ReDim varArray(UBound(varColumns))
    Debug.Print UBound(varArray)
 
    Dim i As Integer

    For Each varLabColumnName In varColumns
        varLabColumnName = ReplaceNewline(varLabColumnName)
        varLabColumnName = ReplaceDoubleQuotes(varLabColumnName)
        
'        Debug.Print "varlabcolumnname: " & varLabColumnName
    
        If InStr(1, varLabColumnName, "date") = 1 Then
            Dim strNPSColumnName As String
            ' Get previous nps name.
            ' This works, since lab dates are to the right of the lab measurments,
            ' so i will never be less than 0.
            strNPSColumnName = varArray(i - 1).NPSName
            
            If InStr(1, strNPSColumnName, "dup") = 1 Then
                strNPSColumnName = Right(strNPSColumnName, Len(strNPSColumnName) - 3) & "labdate2"
            ElseIf InStr(1, strNPSColumnName, "tri") = 1 Then
                strNPSColumnName = Right(strNPSColumnName, Len(strNPSColumnName) - 3) & "labdate3"
            Else
                strNPSColumnName = strNPSColumnName & "labdate"
            End If
            
            varArray(i).LabName = varLabColumnName
            varArray(i).NPSName = strNPSColumnName
        Else
            varArray(i).LabName = varLabColumnName
            varArray(i).NPSName = LabNameToNPSName(varLabColumnName)
        End If
        i = i + 1
    Next
    
End Sub

' WriteArrayToFile
Public Sub WriteArrayToFile(strFilePath As String)
    Dim fso As Scripting.FileSystemObject
    Dim f As Scripting.TextStream
    
    Set fso = New Scripting.FileSystemObject
    
    Set f = fso.OpenTextFile(strFilePath, ForWriting, True)
    Dim i As Integer

    Dim strLabColumns As String
    Dim strNPSColumns As String
    While i <= UBound(varArray)
        strLabColumns = strLabColumns & varArray(i).LabName & vbTab
        strNPSColumns = strNPSColumns & varArray(i).NPSName & vbTab
        i = i + 1
    Wend
    f.WriteLine strLabColumns
    f.WriteLine strNPSColumns
    f.Close
    
End Sub


' ReplaceQuotes
Public Function ReplaceDoubleQuotes(var As Variant) As Variant
    If var <> "" Then
        If Asc(Right(var, 1)) = Asc(Chr(34)) Then
            var = Left(var, Len(var) - 1)
        End If
    
        If Asc(Left(var, 1)) = Asc(Chr(34)) Then
            var = Right(var, Len(var) - 1)
        End If
    End If
    ReplaceDoubleQuotes = var
End Function

' ReplaceNewline
Public Function ReplaceNewline(var As Variant, Optional strReplace As String) As Variant
    ' Need to check 'vbcrlf' first, since 'cr' and 'lf' are contained in it.
    If InStr(var, vbCrLf) > 0 Then
        ReplaceNewline = Replace(var, vbCrLf, strReplace)
'        Debug.Print "vbcrlf: " & ReplaceNewline
    ElseIf InStr(var, vbCr) > 0 Then
        ReplaceNewline = Replace(var, vbCr, strReplace)
'        Debug.Print "vbcr: " & ReplaceNewline
    ElseIf InStr(var, vbLf) > 0 Then
        ReplaceNewline = Replace(var, vbLf, strReplace)
'        Debug.Print "vblf: " & ReplaceNewline
    Else
        ReplaceNewline = var
'        Debug.Print "nothing: " & ReplaceNewline
    End If
End Function

Public Function LabNameToNPSName(varLabName As Variant) As String
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim strSQL As String
    
    strSQL = "SELECT nps_name " & _
             "FROM sys_column_xref " & _
             "WHERE Replace(lab_name,' ','') = '" & Replace(varLabName, " ", "") & "'" & _
             "  AND lab_name IS NOT NULL"
        
    Set db = Access.CurrentDb
    
    Set rst = db.OpenRecordset(strSQL)

    If Not rst.EOF Then
        LabNameToNPSName = rst.Fields("nps_name").Value
    Else
        LabNameToNPSName = ""
    End If
    
    rst.Close
    Set rst = Nothing
    Set db = Nothing

End Function

Public Function OpenFile(strFilePath As String) As Variant
    Dim fso As Scripting.FileSystemObject
    Set fso = New Scripting.FileSystemObject
    
    Dim f As Scripting.TextStream
    
    Set f = fso.OpenTextFile(strFilePath)

    Dim var As Variant
    var = f.ReadAll
    OpenFile = Trim(var)
    
    f.Close

End Function


