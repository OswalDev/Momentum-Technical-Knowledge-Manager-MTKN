Option Compare Database
Option Explicit

'==============================================================================
' frmKnowledgeBase - unified search over published documents and SOPs.
'
' qryKnowledgeBaseSearch enforces approved, currently published and
' non-archived material (BR-17, BR-18), so the form binds every filter and
' presents the rows. It does not assemble SQL.
'==============================================================================

Private Sub Form_Load()

    Me!lstResults.ColumnCount = 9
    ' Nine columns, 14000 twips (24.7cm) of list width.
    Me!lstResults.ColumnWidths = "2cm;2.4cm;7.2cm;3.4cm;2.2cm;2.2cm;2cm;2cm;0cm"
    UiListHeaders Me!lstResults, _
                  "Kind;Code;Title;Category;Version;Status;Steps;Devices;", "lstResultsHead"
    Me!lstResults.BoundColumn = 1

    Me!cboKind.RowSourceType = "Value List"
    Me!cboKind.RowSource = "All;Document;Procedure"
    Me!cboKind.Value = "All"

    UiFillCombo Me!cboCategory, QUERY_LOOKUP_CATEGORIES, _
                "CategoryID;CategoryName", "IncludeInactive", False
    Me!cboCategory.ColumnCount = 2
    Me!cboCategory.ColumnWidths = "0cm;6cm"
    Me!cboCategory.BoundColumn = 1
    Me!cboCategory.Value = Null

    SearchKnowledge
End Sub

Private Sub cmdSearch_Click()
    SearchKnowledge
End Sub

Private Sub cboKind_AfterUpdate()
    SearchKnowledge
End Sub

Private Sub cboCategory_AfterUpdate()
    SearchKnowledge
End Sub

Private Sub SearchKnowledge()

    Dim categoryID As Long
    Dim resultKind As String

    If IsNull(Me!cboCategory.Value) Then categoryID = 0 Else categoryID = CLng(Me!cboCategory.Value)
    resultKind = UiText(Me!cboKind.Value)
    If Len(resultKind) = 0 Then resultKind = "All"

    On Error GoTo Failed

    UiFillList Me!lstResults, QUERY_KNOWLEDGE_SEARCH, _
               "ResultKind;ResultCode;ResultTitle;CategoryName;VersionNumber;VersionStatus;StepCount;DeviceCount;EntityID", _
               "SearchText", UiText(Me!txtSearch.Value), _
               "CategoryID", categoryID, _
               "ResultKind", resultKind, _
               "ServiceText", "", _
               "ProtocolText", "", _
               "Manufacturer", "", _
               "ModelName", ""

    Me!lblCount.Caption = Me!lstResults.ListCount & " result(s)"
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The search could not be run: " & Err.Description
End Sub

Private Sub lstResults_DblClick(Cancel As Integer)
    OpenSelectedResult
End Sub

Private Sub cmdOpen_Click()
    OpenSelectedResult
End Sub

Private Sub OpenSelectedResult()

    Dim resultKind As String
    Dim entityID As Long

    If Me!lstResults.ListIndex < 0 Then
        Me!lblStatus.Caption = "Select a result first."
        Exit Sub
    End If

    resultKind = Me!lstResults.Column(0)
    entityID = CLng(Me!lstResults.Column(8))

    If resultKind = "Document" Then
        OpenDocumentDetails entityID, Me.Name
    Else
        TempVars.Add "mtkmProcedureID", entityID
        DoCmd.OpenForm "frmProcedureDetails", acNormal
        DoCmd.Close acForm, Me.Name, acSaveNo
    End If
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

Private Sub cmdCases_Click()
    OpenReferenceCases
End Sub

Private Sub cmdVersions_Click()
    OpenVersionControl
End Sub

Private Sub cmdReports_Click()
    OpenReports
End Sub

Private Sub cmdSettings_Click()
    OpenSettings
End Sub
