Option Compare Database
Option Explicit

'==============================================================================
' frmSettings - runtime configuration stored in tblSettings.
'
' The grid is read from qrySettingsList. Editing is restricted to existing
' keys: a blank value for a required key is refused, and every change is
' audited with the Windows user and the time.
'==============================================================================

Private mSelectedSettingID As Long

Private Sub Form_Load()

    Me!lstSettings.ColumnCount = 5
    Me!lstSettings.ColumnWidths = "0cm;5.2cm;6.4cm;9cm;3.2cm"
    Me!lstSettings.BoundColumn = 1
    RefreshSettings
End Sub

Private Sub RefreshSettings()

    On Error GoTo Failed

    UiFillList Me!lstSettings, QUERY_SETTINGS_LIST, _
               "SettingID;SettingKey;SettingValue;SettingDescription;UpdatedAt"

    Me!lblCount.Caption = Me!lstSettings.ListCount & " setting(s)"
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The settings could not be loaded: " & Err.Description
End Sub

Private Sub lstSettings_AfterUpdate()
    ShowSelectedSetting
End Sub

Private Sub ShowSelectedSetting()

    mSelectedSettingID = UiSelectedId(Me!lstSettings, 0)
    If mSelectedSettingID <= 0 Then Exit Sub

    Me!txtSettingKey.Value = Me!lstSettings.Column(1)
    Me!txtSettingValue.Value = Me!lstSettings.Column(2)
    Me!lblDescription.Caption = Me!lstSettings.Column(3)
End Sub

Private Sub cmdSave_Click()

    Dim newValue As String
    Dim key As String
    Dim rs As DAO.Recordset

    If mSelectedSettingID <= 0 Then
        Me!lblStatus.Caption = "Select a setting first."
        Exit Sub
    End If

    key = UiText(Me!txtSettingKey.Value)
    newValue = UiText(Me!txtSettingValue.Value)

    If SettingIsRequired(key) And Len(newValue) = 0 Then
        Me!lblStatus.Caption = "Setting '" & key & "' requires a value."
        Exit Sub
    End If

    On Error GoTo Failed
    Set rs = CurrentDb.OpenRecordset("tblSettings", dbOpenDynaset)
    rs.FindFirst "SettingID = " & mSelectedSettingID
    If rs.NoMatch Then
        Me!lblStatus.Caption = "The setting row was not found."
        rs.Close
        Exit Sub
    End If

    rs.Edit
    rs!SettingValue = newValue
    rs!UpdatedAt = Now
    rs.Update
    rs.Close

    WriteAuditEntry ACTION_UPDATE, "tblSettings", mSelectedSettingID, _
        "Setting '" & key & "' changed to '" & Left$(newValue, 200) & "'."
    Me!lblStatus.Caption = "Setting '" & key & "' saved."
    RefreshSettings
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The setting could not be saved: " & Err.Description
End Sub

Private Function SettingIsRequired(ByVal SettingKey As String) As Boolean

    Select Case UCase$(SettingKey)
        Case "DOCUMENTREPOSITORY", "DEFAULTREVIEWDAYS", _
             "ARCHIVEPOLICYENABLED", "MAXDOCUMENTS", "EXPORTDIRECTORY"
            SettingIsRequired = True
        Case Else
            SettingIsRequired = False
    End Select
End Function

Private Sub cmdRevert_Click()
    ShowSelectedSetting
    Me!lblStatus.Caption = "Changes reverted."
End Sub

Private Sub cmdDashboard_Click()
    OpenDashboard
End Sub

Private Sub cmdDocuments_Click()
    OpenDocuments
End Sub

Private Sub cmdProcedures_Click()
    OpenProcedures
End Sub

Private Sub cmdKnowledgeBase_Click()
    OpenKnowledgeBase
End Sub

Private Sub cmdCases_Click()
    OpenReferenceCases
End Sub

Private Sub cmdVersions_Click()
    OpenVersionControl
End Sub

Private Sub cmdReports_Click()
    OpenReports
End Sub
