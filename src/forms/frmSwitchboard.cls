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
' License: The Unlicense (Public Domain)
' ******************************

Private Sub cmdMapLabToNPSNames_Click()
    DoCmd.OpenForm "frmFileAndDirectoryPaths", acNormal
End Sub

Private Sub cmdOpenDataUploadUtility_Click()
    DoCmd.OpenForm "frmDataUploadUtility", acNormal
End Sub

Private Sub cmdOpenTransformController_Click()
    DoCmd.OpenForm "frmTransformController", acNormal
End Sub
