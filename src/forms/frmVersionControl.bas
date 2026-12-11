Option Compare Database
Option Explicit

'==============================================================================
' frmVersionControl - the version history of one document, with promotion.
'
' The document is carried by TempVars("mtkmDocumentID"). History comes from
' qryVersionHistory; promotion goes through modBusinessRules.PromoteVersion,
' which owns the BR-10 transaction. Demotion is explicit and audited.
'==============================================================================

Private mDocumentID As Long

Private Sub Form_Load()

    If IsNumeric(TempVars("mtkmDocumentID").Value) Then
        mDocumentID = CLng(TempVars("mtkmDocumentID").Value)
    Else
        mDocumentID = 0
    End If

    Me!lstVersions.ColumnCount = 8
    Me!lstVersions.ColumnWidths = "0cm;2.2cm;2.8cm;3cm;6cm;3cm;3cm;3.2cm"
    Me!lstVersions.BoundColumn = 1
    RefreshVersions
End Sub

Private Sub RefreshVersions()

    If mDocumentID <= 0 Then
        Me!lblDocument.Caption = "No document selected. Open this screen from the document register."
        Me!lstVersions.RowSourceType = "Value List"
        Me!lstVersions.RowSource = ""
        Exit Sub
    End If

    On Error GoTo Failed

    UiFillList Me!lstVersions, "qryVersionHistory", _
               "VersionID;VersionNumber;VersionStatus;IsCurrentPublished;VersionTitle;CreatedAt;CreatedByName;ReviewedByName", _
               "DocumentID", mDocumentID

    Me!lblDocument.Caption = DocumentTitle(mDocumentID)
    Me!lblCount.Caption = Me!lstVersions.ListCount & " version(s)"
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The version history could not be loaded: " & Err.Description
End Sub

Private Function DocumentTitle(ByVal DocumentID As Long) As String

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_DOCUMENTS_LIST, _
                         "SearchText", "", "CategoryID", 0&, _
                         "StatusFilter", "", "IncludeArchived", True)
    Do While Not rs.EOF
        If CLng(rs!DocumentID) = DocumentID Then
            DocumentTitle = rs!DocumentCode & " - " & rs!DocumentTitle
            rs.Close
            Exit Function
        End If
        rs.MoveNext
    Loop
    rs.Close
    Exit Function

Failed:
    DocumentTitle = ""
End Function

Private Sub lstVersions_AfterUpdate()
    ShowSelectedVersion
End Sub

Private Sub ShowSelectedVersion()

    Dim versionID As Long
    Dim rs As DAO.Recordset

    versionID = UiSelectedId(Me!lstVersions, 0)
    If versionID <= 0 Then Exit Sub

    On Error GoTo Failed
    Set rs = UiOpenQuery("qryVersionDetail", "VersionID", versionID)
    If Not rs.EOF Then
        Me!lblVersionNumber.Caption = Nz(rs!VersionNumber, "-")
        Me!lblVersionTitle.Caption = Nz(rs!VersionTitle, "")
        Me!lblStorage.Caption = Nz(rs!StorageType, "")
        Me!lblLocation.Caption = Nz(rs!FileLocation, "")
        Me!lblCreated.Caption = Format$(Nz(rs!CreatedAt, Now), "yyyy-mm-dd hh:nn")
        Me!lblReviewed.Caption = Format$(Nz(rs!ReviewedAt, Now), "yyyy-mm-dd hh:nn")
        Me!lblApproved.Caption = Format$(Nz(rs!ApprovedAt, Now), "yyyy-mm-dd hh:nn")
        Me!txtChangeSummary.Value = Nz(rs!ChangeSummary, "")
    End If
    rs.Close
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The version detail could not be loaded: " & Err.Description
End Sub

Private Sub cmdPromote_Click()

    Dim versionID As Long
    Dim reason As String

    versionID = UiSelectedId(Me!lstVersions, 0)
    If versionID <= 0 Then
        Me!lblStatus.Caption = "Select a version first."
        Exit Sub
    End If

    If Not PromoteVersion(versionID, reason) Then
        Me!lblStatus.Caption = reason
        Exit Sub
    End If

    Me!lblStatus.Caption = "Version promoted to current published."
    RefreshVersions
End Sub

Private Sub cmdDemote_Click()

    Dim versionID As Long
    Dim reason As String

    versionID = UiSelectedId(Me!lstVersions, 0)
    If versionID <= 0 Then
        Me!lblStatus.Caption = "Select a version first."
        Exit Sub
    End If

    reason = Trim$(InputBox("Reason for demoting this version:", "Demote version"))
    If Len(reason) = 0 Then
        Me!lblStatus.Caption = "A reason is required to demote a version."
        Exit Sub
    End If

    DemoteVersion versionID, reason
    RefreshVersions
End Sub

Private Sub DemoteVersion(ByVal VersionID As Long, ByVal Reason As String)

    Dim db As DAO.Database
    Dim rs As DAO.Recordset

    On Error GoTo Failed

    Set db = CurrentDb
    db.BeginTrans
    Set rs = db.OpenRecordset("tblDocumentVersions", dbOpenDynaset)
    rs.FindFirst "VersionID = " & VersionID
    If rs.NoMatch Then
        Me!lblStatus.Caption = "The version row was not found."
        rs.Close
        db.Rollback
        Exit Sub
    End If

    rs.Edit
    rs!IsCurrentPublished = False
    rs!VersionStatus = "Archived"
    rs.Update
    rs.Close
    db.CommitTrans

    WriteAuditEntry ACTION_ARCHIVE, "tblDocumentVersions", VersionID, _
        "Version demoted: " & Reason
    Me!lblStatus.Caption = "Version demoted and archived."
    Exit Sub

Failed:
    On Error Resume Next
    db.Rollback
    On Error GoTo 0
    Me!lblStatus.Caption = "The version could not be demoted: " & Err.Description
End Sub

Private Sub cmdNewVersion_Click()

    If mDocumentID <= 0 Then
        Me!lblStatus.Caption = "No document selected."
        Exit Sub
    End If

    OpenDocumentDetails mDocumentID, Me.Name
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

Private Sub cmdReports_Click()
    OpenReports
End Sub

Private Sub cmdSettings_Click()
    OpenSettings
End Sub
