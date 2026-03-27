Attribute VB_Name = "modUtility"
Option Compare Database
Option Explicit

' ******************************
' Created by: Nick Bywater
' Created for: National Park Service, CAKN
' Application created on: 2020-June
' License: Public Domain
' ******************************

Public Enum LabTest
    Duplicate
    TRIPLICATE
End Enum

Public Const DUP As String = "dup" ' duplicate
Public Const TRI As String = "tri" ' tripliate

Public Enum UpdateAction
    UPDATE_NOTES
    REMOVE_ASTERISK
End Enum

Public Const LABDATE = "labdate"
Public Const LABDATE2 = "labdate2"
Public Const LABDATE3 = "labdate3"

Public Enum NameFormat
    ACCESS_TYPE
    FILE_TYPE
End Enum

' CreateAdditionalFields
Public Sub CreateAdditionalFields(strTableName As String)
    Dim strSQL As String
    Dim db As DAO.Database
'    Dim qry As DAO.QueryDef

    Set db = Access.CurrentDb

    strSQL = "ALTER TABLE [" & strTableName & "] " & _
            "ADD pond_name Text, " & _
            "sample_number Text, " & _
            "sample_date Date, " & _
            "chem_lab Text, " & _
            "chem_method Text, " & _
            "utnnotes Text, " & _
            "tdnnotes Text, " & _
            "tdpnotes Text, " & _
            "utpnotes Text, " & _
            "opnotes Text, " & _
            "phnotes Text, " & _
            "alknotes Text, " & _
            "condnotes Text, "
    strSQL = strSQL & _
            "no3nnotes Text, " & _
            "nh3nnotes Text, " & _
            "sinotes Text, " & _
            "nanotes Text, " & _
            "knotes Text, " & _
            "canotes Text, " & _
            "mgnotes Text, " & _
            "so4snotes Text, " & _
            "clnotes Text, " & _
            "docnotes Text, " & _
            "dup Text;"

    db.Execute strSQL, dbFailOnError

End Sub

' UpdatePondname
Public Sub UpdatePondname(strTableName As String)
    Dim strSampleID As String
    Dim db As DAO.Database
    Dim rst As DAO.Recordset

    Set db = Access.CurrentDb
    Set rst = db.OpenRecordset(strTableName)

    While Not rst.EOF
        strSampleID = rst.Fields("sample_id").Value
        If strSampleID Like "????-###?" Then ' Effectively removes any suffixed letters, such as 'C' in 'BELA-088C'.
            rst.Edit
            rst.Fields("pond_name").Value = UCase(Left(Trim(strSampleID), 8))
            rst.Update
        ElseIf strSampleID Like "????-###" Then
            rst.Edit
            rst.Fields("pond_name").Value = UCase(strSampleID)
            rst.Update
        Else
            rst.Edit
            rst.Fields("pond_name").Value = strSampleID
            rst.Update
        End If

        rst.MoveNext
    Wend

    Set db = Nothing
    rst.Close
    Set rst = Nothing

End Sub

'UpdateSampleNumber
Public Sub UpdateSampleNumber(strTableName As String)
    Dim strSampleID As String
    Dim db As DAO.Database
    Dim rst As DAO.Recordset

    Set db = Access.CurrentDb
    Set rst = db.OpenRecordset(strTableName)

    While Not rst.EOF
        strSampleID = rst.Fields("sample_id").Value
        If strSampleID Like "????-###?" Then ' Example: 'BELA-088C'
            rst.Edit
            rst.Fields("sample_number").Value = UCase(Right([strSampleID], 1))
            rst.Update
        ElseIf strSampleID Like "????-###" Then ' Example: 'BELA-088'. Assume 'A'.
            rst.Edit
            rst.Fields("sample_number").Value = "A"
            rst.Update
        Else ' Example: 'Long Lake'
            rst.Edit
            rst.Fields("sample_number").Value = "A"
            rst.Update
        End If

        rst.MoveNext
    Wend

    Set db = Nothing
    rst.Close
    Set rst = Nothing

End Sub

' UpdateSampledate
Public Sub UpdateSampledateWithColName(strIntermediateTableName As String, strSampleDateColumnName As String)
    Dim db As DAO.Database
    Dim rstTarget As DAO.Recordset

    Set db = Access.CurrentDb
    Set rstTarget = db.OpenRecordset(strIntermediateTableName)

    While Not rstTarget.EOF
        If IsDate(rstTarget.Fields(strSampleDateColumnName).Value) Then
            rstTarget.Edit
            rstTarget.Fields("sample_date").Value = rstTarget.Fields(strSampleDateColumnName).Value
            rstTarget.Update
        End If
        rstTarget.MoveNext
    Wend

End Sub

' UpdateSampledate
Public Sub UpdateSampledateWithEventTbl(strIntermediateTableName As String, strEventsTableName As String, optgSearchParameter As Access.OptionGroup)
    Dim db As DAO.Database
    Dim rstTarget As DAO.Recordset
    Dim rstEvents As DAO.Recordset
    Dim strSearch As String
    Dim intSearchPrecedence As Integer
    Const FIRST As Integer = 1
    Const LAST As Integer = 2

    Set db = Access.CurrentDb
    Set rstTarget = db.OpenRecordset(strIntermediateTableName)
    Set rstEvents = db.OpenRecordset(strEventsTableName, dbOpenSnapshot)

    intSearchPrecedence = optgSearchParameter.Value

    While Not rstTarget.EOF
        strSearch = "pond_name = " & "'" & rstTarget.Fields("pond_name").Value & "'"

        If intSearchPrecedence = FIRST Then
            rstEvents.FindFirst strSearch
        ElseIf intSearchPrecedence = LAST Then
            rstEvents.FindLast strSearch
        End If

        If Not rstEvents.NoMatch Then
            rstTarget.Edit
            rstTarget.Fields("sample_date").Value = rstEvents.Fields("sample_date").Value
            rstTarget.Update
        End If

        rstTarget.MoveNext
    Wend

End Sub

' TransformDuplicates
Public Sub TransformDuplicates(strTableName As String, lTest As LabTest)
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim tbl As DAO.TableDef
    Dim strDupPrefix As String
    Dim colDictRecords As VBA.Collection
    Set colDictRecords = New VBA.Collection

    Set db = Access.CurrentDb
    Set rst = db.OpenRecordset(strTableName)

    If lTest = Duplicate Then
        strDupPrefix = DUP
    ElseIf lTest = TRIPLICATE Then
        strDupPrefix = TRI
    End If

    While Not rst.EOF
        Dim fld As DAO.Field
        Dim dict As Scripting.Dictionary
        Set dict = New Scripting.Dictionary

        For Each fld In rst.Fields
            If InStr(fld.Name, strDupPrefix) = 1 Then
                Dim strFieldName As String
                Dim strLabFieldName As String

                strFieldName = fld.Name

                If strDupPrefix = DUP Then
                    strLabFieldName = Right(strFieldName, Len(strFieldName) - 3) & LABDATE2
                ElseIf strDupPrefix = TRI Then
                    strLabFieldName = Right(strFieldName, Len(strFieldName) - 3) & LABDATE3
                End If

                If strFieldName <> DUP Then
                    Dim varFieldValue As Variant
                    Dim varLabFieldValue As Variant

                    varFieldValue = rst.Fields(strFieldName).Value

                    If Not IsNull(varFieldValue) Then
                        varLabFieldValue = rst.Fields(strLabFieldName).Value
                        dict.Add strFieldName, varFieldValue
                        dict.Add strLabFieldName, varLabFieldValue
                    End If
                End If
            End If
        Next

        If dict.Count <> 0 Then
            dict.Add "pond_name", rst.Fields("pond_name").Value
            dict.Add "sample_date", rst.Fields("sample_date").Value
            dict.Add "sample_number", rst.Fields("sample_number").Value
            dict.Add "projcodenum", rst.Fields("projcodenum").Value
            dict.Add "projcode", rst.Fields("projcode").Value
            dict.Add "lab_num", rst.Fields("lab_num").Value
            dict.Add "sample_id", rst.Fields("sample_id").Value
            dict.Add "notes", rst.Fields("notes").Value
            dict.Add "deliv_date", rst.Fields("deliv_date").Value
            dict.Add "comments", rst.Fields("comments").Value

            colDictRecords.Add dict
        End If

        rst.MoveNext
    Wend

    AddRecords rst, colDictRecords

    rst.Close
    Set rst = Nothing
End Sub

' AddRecords
Public Sub AddRecords(rst As DAO.Recordset, colDictRecords As VBA.Collection)
    Dim d As Variant

    For Each d In colDictRecords
        Dim strPondName As String
        Dim strSampleDate As String
        Dim k As Variant

        rst.AddNew

        For Each k In d.Keys
            Dim strTargetFieldName As String

            ' Populate the non-duplicate or non-triplicate columns.
            ' - Remove the any asterisk prefixes.
            ' Populate the '<parameter>notes' columns.
            ' - Keep the prefixed asterisk for the note columms.
            If InStr(k, DUP) = 1 Or InStr(k, TRI) = 1 Then
                strTargetFieldName = Right(k, Len(k) - 3)
                rst.Fields(strTargetFieldName).Value = d.Item(k)
                rst.Fields(strTargetFieldName & "notes").Value = d.Item(k)

                ' Assign '1' to the 'dup' column,
                ' if it has not be assign '1' already.
                If IsNull(rst.Fields(DUP).Value) Then
                    rst.Fields(DUP).Value = 1
                End If

            ' Populate the non-duplicate-lab or non-triplicate-lab columns.
            ElseIf InStr(k, LABDATE) > 1 Then
                strTargetFieldName = Left(k, Len(k) - 1)
                rst.Fields(strTargetFieldName).Value = d.Item(k)
            Else
                rst.Fields(k).Value = d.Item(k)
            End If
        Next
        rst.Update
    Next
End Sub

' RemoveAsterisk
Public Function RemoveAsterisk(varFieldValue As Variant) As Variant
    ' Is the first character an asterisk?
    If InStr(varFieldValue, "*") = 1 Then
        RemoveAsterisk = Right(varFieldValue, Len(varFieldValue) - 1)
    Else
        RemoveAsterisk = varFieldValue
    End If
End Function

Public Sub UpdateDupColumn(strTableName As String)
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim tbl As DAO.TableDef

    Set db = Access.CurrentDb
    Set rst = db.OpenRecordset(strTableName)

    While Not rst.EOF
        If IsNull(rst.Fields(DUP).Value) Then
            rst.Edit
            rst.Fields(DUP).Value = 0
            rst.Update
        End If
        rst.MoveNext
    Wend

    rst.Close
    Set rst = Nothing
    Set db = Nothing
End Sub

' UpdateFields
Public Sub UpdateFields(strTableName As String, uAction As UpdateAction)
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim tbl As DAO.TableDef
    Dim col As VBA.Collection
    Set col = New VBA.Collection

    Set db = Access.CurrentDb
    Set rst = db.OpenRecordset(strTableName)

    col.Add "ph"
    col.Add "alk"
    col.Add "cond"
    col.Add "doc"
    col.Add "nh3n"
    col.Add "no3n"
    col.Add "op"
    col.Add "si"
    col.Add "tdn"
    col.Add "tdp"
    col.Add "utn"
    col.Add "utp"
    col.Add "cl"
    col.Add "so4s"
    col.Add "na"
    col.Add "k"
    col.Add "ca"
    col.Add "mg"

    While Not rst.EOF
        Dim fld As DAO.Field
        Dim strFieldName As String
        Dim varFieldValue As Variant

        rst.Edit
        For Each fld In rst.Fields
            strFieldName = fld.Name
            If InCollection(strFieldName, col) Then
                varFieldValue = rst.Fields(strFieldName).Value
                If Not IsNull(varFieldValue) Then
                    Select Case uAction
                        Case UPDATE_NOTES
                            rst.Fields(strFieldName & "notes").Value = varFieldValue
                        Case REMOVE_ASTERISK
                            rst.Fields(strFieldName).Value = RemoveAsterisk(varFieldValue)
                    End Select
                End If
            End If
        Next
        rst.Update
        rst.MoveNext
    Wend

    rst.Close
    Set rst = Nothing
End Sub

' InCollection
Public Function InCollection(strValue As String, col As VBA.Collection) As Boolean
    Dim var As Variant

    On Error GoTo ErrorHandler

    For Each var In col
        If var = strValue Then
            InCollection = True
            GoTo ExitFunction
        End If
    Next

ExitFunction:
    Exit Function

ErrorHandler:
    Debug.Print Err.Number
    Debug.Print Err.Description

End Function

Public Function DateTimeToDate(varDateTime As Variant) As Variant
    Dim intYear As Integer
    Dim intMonth As Integer
    Dim intDay   As Integer

    intYear = Year(varDateTime)
    intMonth = Month(varDateTime)
    intDay = Day(varDateTime)

    DateTimeToDate = CStr(intYear) & "-" & PrefixZero(intMonth) & "-" & PrefixZero(intDay)
End Function

Public Function DateTimeToTime(varDateTime As Variant) As String
    Dim intHour As Integer
    Dim intMinute As Integer
    Dim intSecond  As Integer

    intHour = Hour(varDateTime)
    intMinute = Minute(varDateTime)
    intSecond = Second(varDateTime)

    DateTimeToTime = "1900-01-01 " & PrefixZero(intHour) & ":" & PrefixZero(intMinute) & ":" & PrefixZero(intSecond)
End Function

Private Function PrefixZero(intValue As Integer) As String
    Dim strDigits As String
    strDigits = CStr(intValue)

    If Len(strDigits) = 1 Then
        PrefixZero = "0" & strDigits
    Else
        PrefixZero = strDigits
    End If
End Function

Public Function DateTimeToString(nf As NameFormat) As String
    Dim dt As Date
    Dim strDate As String
    Dim strTime As String

    dt = Now()

    strDate = CStr(Year(dt)) & "-" & PrefixZero(Month(dt)) & "-" & PrefixZero(Day(dt))

    If nf = FILE_TYPE Then
        strTime = PrefixZero(Hour(dt)) & "." & PrefixZero(Minute(dt)) & "." & PrefixZero(Second(dt))
    Else: nf = ACCESS_TYPE
        strTime = PrefixZero(Hour(dt)) & ":" & PrefixZero(Minute(dt)) & ":" & PrefixZero(Second(dt))
    End If

    DateTimeToString = strDate & "T" & strTime
End Function

Public Function GetDatabaseFileName() As String
    Dim db As DAO.Database
    Dim fso As Scripting.FileSystemObject
    Dim strName As String

    Set db = Access.CurrentDb

    strName = db.Name

    Set fso = New Scripting.FileSystemObject

    GetDatabaseFileName = fso.GetFileName(strName)

    Set fso = Nothing
    Set db = Nothing

End Function

Public Sub ListTables(cboTarget As Access.ComboBox)
    Dim db As DAO.Database
    Dim tbl As DAO.TableDef

    Set db = Access.CurrentDb

    For Each tbl In db.TableDefs
        If tbl.Attributes = 0 Then
            cboTarget.AddItem tbl.Name
        End If
    Next
End Sub

Public Sub ListQueries(cboTarget As Access.ComboBox)
    Dim db As DAO.Database
    Dim qry As DAO.QueryDef

    Set db = Access.CurrentDb

    For Each qry In db.QueryDefs
        If qry.Type = dbQSelect Then
            cboTarget.AddItem qry.Name
        End If
    Next
End Sub

Public Sub EmptyComboBox(cbo As Access.ComboBox)
    Dim x As Long

    For x = cbo.ListCount - 1 To 0 Step -1
        cbo.RemoveItem x
    Next
End Sub
