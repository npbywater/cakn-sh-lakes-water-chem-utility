Attribute VB_Name = "modTest"
Option Compare Database
Option Explicit

Public Sub Test()
'    Dim strTableName As String
'    strTableName = "WaterChemXXXX"
'    Dim strTargetTable As String
'    strTargetTable = "test_2"
'
'    Debug.Print "Create additonal fields."
'    modUtility.CreateAdditionalFields strTableName
'    Debug.Print "Update pond names."
'    modUtility.UpdatePondname strTableName
'    Debug.Print "Update sample dates."
'    modUtility.UpdateSampledate strTableName, "sampledates_greater_than_august"
'    Debug.Print "Transform duplicates."
'    modUtility.TransformDuplicates strTableName, modUtility.DUPLICATE
'    Debug.Print "Transform triplicates."
'    modUtility.TransformDuplicates strTableName, modUtility.TRIPLICATE
'    Debug.Print "Populate note fields."
'    modUtility.PopulateFields modUtility.UPDATE_NOTES
'    Debug.Print "Remove asterisks from value."
'    modUtility.PopulateFields modUtility.REMOVE_ASTERISK
'    Debug.Print "Create target table."
    
'    If HasTable(strTargetTable) Then
'        Dim intYesNo As Integer
'        intYesNo = MsgBox("The target table '" & strTargetTable & "' exists. Replace it?", vbYesNo, "Transform controller help")
'
'        If intYesNo = vbYes Then
'            Dim db As DAO.Database
'            db.TableDefs.Delete strTargetTable
'
'        End If
'
'    Else
'        modSQL.CreateTable Access.CurrentDb, strTargetTable
'    End If
'
'    Debug.Print "Populate target table."
'    modSQL.PoplulateTargetTable "WaterChemXXXX", strTargetTable
'
'    Debug.Print "DONE!"
End Sub


Public Sub CreateTargetTable()
    modSQL.CreateTable Access.CurrentDb, "test_2"
End Sub

Public Sub PopulatWaterSamples()
    modSQL.PoplulateTargetTable "WaterChemXXXX", "test_2"
   
End Sub


Public Sub testListQueries(Optional cboTarget As Access.ComboBox)
    Dim db As DAO.Database
    Dim qry As DAO.QueryDef
    
    Set db = Access.CurrentDb

    For Each qry In db.QueryDefs
        Debug.Print qry.Name
'        If tbl.Attributes = 0 Then
'            cboTarget.AddItem tbl.Name
'        End If
    Next
End Sub

Public Sub CopyTable()
    DoCmd.CopyObject , "test222", acTable, "dataset-1"
End Sub

Public Sub PrintColumns(strTableName As String)
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim db As DAO.Database
    Set db = Access.CurrentDb
    
    Set tbl = db.TableDefs(strTableName)
    
    For Each fld In tbl.Fields
        Debug.Print fld.Name & "," & fld.Type & "," & fld.Size & "," & fld.Attributes
'        Debug.Print fld.Name
    Next
End Sub

Public Sub isthisempty()
    Dim var As Variant
    Dim str As String
    
    
    
    Debug.Print "is empty: " & IsEmpty(var)
    Debug.Print "is empty: " & IsEmpty(str)
End Sub


