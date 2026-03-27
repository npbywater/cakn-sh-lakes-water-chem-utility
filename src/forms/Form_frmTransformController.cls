VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmTransformController"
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

Dim gCounter As Long

Const CHEM_LAB As String = "CCAL"
Const CHEM_LAB_METHOD As String = "CCAL-130801"

Private Sub IncrementCounter()
    gCounter = gCounter + 1
End Sub

' PopulateListBoxes
Private Sub PopulateListBoxes()
    modUtility.EmptyComboBox Me.cboEventsTableName
    If Me.optListQueries.Value Then
        modUtility.ListQueries Me.cboEventsTableName
    Else
        modUtility.ListTables Me.cboEventsTableName
    End If
End Sub

Private Sub cboEventsTableName_GotFocus()
    PopulateListBoxes
End Sub

Private Sub cboSourceSampleDateColumn_AfterUpdate()
    SetControlState
End Sub

Private Sub SetControlState()
    If Nz(Me.cboSourceSampleDateColumn, "") <> "" Then
        Me.cboEventsTableName.Value = Null
        Me.cboEventsTableName.Enabled = False
        Me.optListQueries.Enabled = False
        Me.frameSearchPrecedence.Enabled = False
    Else
        Me.cboEventsTableName.Enabled = True
        Me.optListQueries.Enabled = True
        Me.frameSearchPrecedence.Enabled = True
    End If
End Sub


Private Sub cboSourceSampleDateColumn_GotFocus()
    Dim db As DAO.Database
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim strSourceTableName As String

    strSourceTableName = Nz(Me.cboSourceTableName, "")

    If strSourceTableName <> "" Then
        Set db = Access.CurrentDb
        Set tbl = db.TableDefs(strSourceTableName)

        modUtility.EmptyComboBox Me.cboSourceSampleDateColumn

        For Each fld In tbl.Fields
            Me.cboSourceSampleDateColumn.AddItem fld.Name
        Next

        Set tbl = Nothing
        Set db = Nothing
    End If
End Sub

Private Sub cboSourceTableName_GotFocus()
    modUtility.EmptyComboBox Me.cboSourceTableName
    modUtility.ListTables Me.cboSourceTableName
End Sub

Private Sub cmdClearFields_Click()
    Me.cboSourceTableName.Value = Null
    Me.cboSourceSampleDateColumn.Value = Null
    Me.cboEventsTableName.Value = Null
    Me.txtTargetTableName.Value = Null
    SetControlState
End Sub

Private Sub cmdRefreshDropDowns_Click()
    PopulateListBoxes
End Sub

Private Sub cmdTransform_Click()
    Dim strSourceTableName As String
    Dim strSampleDateColumnName As String
    Dim strEventsTableName As String
    Dim strTargetTableName As String
    Dim strIntermediateTableName As String
    On Error GoTo ErrorHandler

    strSourceTableName = Nz(Me.cboSourceTableName.Value, "")
    strSampleDateColumnName = Nz(Me.cboSourceSampleDateColumn.Value, "")
    strEventsTableName = Nz(Me.cboEventsTableName.Value, "")
    strTargetTableName = Nz(Me.txtTargetTableName.Value, "")

    If strSourceTableName = "" Or Not (strEventsTableName = "" Xor strSampleDateColumnName = "") Or strTargetTableName = "" Then
        If strSourceTableName = "" And Not (strEventsTableName = "" Xor strSampleDateColumnName = "") And strTargetTableName = "" Then
            MsgBox "Please select a source table and either sample date column or event table." & vbCrLf & _
                   "And enter a target table name.", vbInformation, "Transform controller help"
            GoTo ExitSub
        ElseIf strSourceTableName = "" Then
            MsgBox "Please select a source table.", vbInformation, "Transform controller help"
            GoTo ExitSub
        ElseIf Not (strEventsTableName = "" Xor strSampleDateColumnName = "") Then
            MsgBox "Please select either a sample date column or event table.", vbInformation, "Transform controller help"
            GoTo ExitSub
        ElseIf strTargetTableName = "" Then
            MsgBox "Please select a target table.", vbInformation, "Transform controller help"
            GoTo ExitSub
        End If
    ElseIf strSourceTableName = strEventsTableName Or _
           strSourceTableName = strTargetTableName Or _
           strEventsTableName = strTargetTableName Then
        MsgBox "The event and source and target table names must differ.", vbInformation, "Transform controller help"
        GoTo ExitSub
    Else
        DoCmd.Hourglass True
        strIntermediateTableName = strTargetTableName & "_" & DateTimeToString(ACCESS_TYPE)
        Debug.Print "Copy source table to intermediate table '" & strIntermediateTableName & "'"

        Me.txtProcessingLog = "Copy source table to intermediate table '" & strIntermediateTableName & "'."
        DoEvents
        DoCmd.CopyObject , strIntermediateTableName, acTable, strSourceTableName

        Debug.Print "Create additonal fields."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Create additonal fields in intermediate table."
        DoEvents

        modUtility.CreateAdditionalFields strIntermediateTableName

        Debug.Print "Update pond names."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Update pond names in intermediate table."
        DoEvents
        modUtility.UpdatePondname strIntermediateTableName

        Debug.Print "Update sample dates."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Update sample dates in intermediate table."
        DoEvents

        If strSampleDateColumnName <> "" Then
            modUtility.UpdateSampledateWithColName strIntermediateTableName, strSampleDateColumnName
        Else
            modUtility.UpdateSampledateWithEventTbl strIntermediateTableName, strEventsTableName, Me.frameSearchPrecedence
        End If

        Debug.Print "Update sample numbers."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Update sample numbers in intermediate table."
        DoEvents
        modUtility.UpdateSampleNumber strIntermediateTableName

        Debug.Print "Transform duplicates."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Transform duplicates in intermediate table."
        DoEvents
        modUtility.TransformDuplicates strIntermediateTableName, LabTest.Duplicate

        Debug.Print "Transform triplicates."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Transform triplicates in intermediate table."
        DoEvents
        modUtility.TransformDuplicates strIntermediateTableName, LabTest.TRIPLICATE

        Debug.Print "Populate note fields."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Populate note fields in intermediate table."
        DoEvents
        modUtility.UpdateFields strIntermediateTableName, modUtility.UPDATE_NOTES

        Debug.Print "Remove asterisks from value."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Remove asterisks from value in intermediate table."
        DoEvents
        modUtility.UpdateFields strIntermediateTableName, modUtility.REMOVE_ASTERISK

        Debug.Print "Non-duplicated measurement; set dup column = 0."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Non-duplicated measurement; set dup column = 0."
        DoEvents
        modUtility.UpdateDupColumn strIntermediateTableName

        Dim db As DAO.Database
        Set db = Access.CurrentDb

        Debug.Print "Create target table."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Create target table '" & strTargetTableName & "'."
        DoEvents

        If HasTable(db, strTargetTableName) Then
            Dim intYesNo As Integer
            intYesNo = MsgBox("The target table '" & strTargetTableName & _
                              "' exists. Replace it?" & vbCrLf & _
                              "To exit the program click 'No'.", vbYesNo, _
                              "Transform controller help")
            If intYesNo = vbYes Then
                If IsOpen(strTargetTableName, acTable) Then
                    DoCmd.Hourglass False
                    MsgBox "Target table '" & strTargetTableName & "' is open." & vbCrLf & _
                            "Close table and restart transform process." & vbCrLf & _
                            "Program will exit.", vbInformation, "Transform controller help"
                    GoTo ExitSub
                End If
                db.TableDefs.Delete strTargetTableName
                modSQL.CreateTable db, strTargetTableName
            Else
                DoCmd.Hourglass False
                GoTo ExitSub
            End If
        Else
            modSQL.CreateTable db, strTargetTableName
        End If

        Debug.Print "Populate target table."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Populate target table."
        DoEvents
        modSQL.PoplulateTargetTable strIntermediateTableName, strTargetTableName

        Debug.Print "Update target table fields."
        Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Update target table fields."
        DoEvents
        UpdateOtherFields strTargetTableName

    End If
    Me.txtProcessingLog = Me.txtProcessingLog & vbCrLf & "Transform complete."
    DoCmd.Hourglass False
    MsgBox "Transform complete", vbInformation, "Transform controller help"

ExitSub:
    Exit Sub

ErrorHandler:
    Select Case Err.Number
        Case Else
            DoCmd.Hourglass False
            MsgBox "An unanticipated error has occured:" & vbCrLf & _
                   "Error #: " & Err.Number & vbCrLf & _
                   "Description: " & Err.Description, vbInformation, _
                   "Transform controller help"

            Resume ExitSub
    End Select

End Sub

' IsOpen
Private Function IsOpen(strName As String, strType As String) As Boolean
    If Access.SysCmd(acSysCmdGetObjectState, strType, strName) <> 0 Then
        IsOpen = True
    End If
End Function

' UpdateOtherFields
Private Sub UpdateOtherFields(strTargetTableName As String)
    Dim db As DAO.Database
    Dim rst As DAO.Recordset
    Dim fld As DAO.Field
    Dim strFieldName As String

    Set db = Access.CurrentDb

    Set rst = db.OpenRecordset(strTargetTableName)

    While Not rst.EOF
        rst.Edit
        For Each fld In rst.Fields
            strFieldName = fld.Name
            If strFieldName = "CHEM_LAB" Then
                fld.Value = Trim(Me.txtChemLab)
            ElseIf strFieldName = "CHEM_METHOD" Then
                fld.Value = Trim(Me.txtChemMethod)
            ElseIf strFieldName = "COMMENTS" Then
                If Len(fld.Value) <> 0 Then
                    fld.Value = Trim(fld.Value & vbLf & " " & Me.txtLabComments)
                Else
                    fld.Value = Trim(Me.txtLabComments)
                 End If
            ElseIf strFieldName = "THAW_DATE" Then
                fld.Value = Trim(Me.txtThawDate)
            ElseIf strFieldName = "SOURCE" Then
                fld.Value = Trim(Me.txtSourceFileName)
            End If
        Next
        rst.Update
        rst.MoveNext
    Wend

    rst.Close
    Set rst = Nothing
End Sub

Private Sub Form_Load()
    Me.txtChemLab.Value = CHEM_LAB
    Me.txtChemMethod.Value = CHEM_LAB_METHOD
    Me.txtSourceFileName = modUtility.GetDatabaseFileName
    PopulateListBoxes
End Sub

