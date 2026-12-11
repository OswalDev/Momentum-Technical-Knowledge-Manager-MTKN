Option Compare Database
Option Explicit

'==============================================================================
' frmDocumentDetails - the document record and its version history.
'
' The selected document is carried in TempVars("mtkmDocumentID") by the
' register. The version list comes from qryDocumentVersions. Saving writes
' through a DAO recordset, so the form can edit classification without being
' bound to a recordset that a requery would invalidate.
'==============================================================================

Private mDocumentID As Long
Private mVersionID As Long

Private Sub Form_Load()

    ' The grid is configured before the identity guard so the screen is always
    ' composed, even when it is opened without a document.
    Me!lstVersions.ColumnCount = 6
    Me!lstVersions.ColumnWidths = "0cm;2.4cm;3cm;3.2cm;3.2cm;3.4cm"
    UiListHeaders Me!lstVersions, _
                  ";Version;Status;Created;Created by;Reviewed by", "lstVersionsHead"
    Me!lstVersions.BoundColumn = 1

    LoadCategories

    If Not IsNumeric(TempVars("mtkmDocumentID")) Then
        Me!lblStatus.Caption = "No document was selected."
        Exit Sub
    End If

    mDocumentID = CLng(TempVars("mtkmDocumentID"))

    LoadDocument
    LoadVersions
End Sub

'------------------------------------------------------------------------------
' LoadCategories
'
' The category control is a two-column value list. Without it the control has
' nothing to look the stored CategoryID up in and shows the bare number.
'------------------------------------------------------------------------------
Private Sub LoadCategories()

    On Error GoTo Failed

    UiFillCombo Me!cboCategory, QUERY_LOOKUP_CATEGORIES, _
                "CategoryID;CategoryName", "IncludeInactive", True
    Me!cboCategory.ColumnCount = 2
    Me!cboCategory.ColumnWidths = "0cm;6cm"
    Me!cboCategory.BoundColumn = 1
    Me!cboCategory.Value = Null
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The categories could not be loaded: " & Err.Description
End Sub

Private Sub LoadDocument()

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_DOCUMENTS_LIST, _
                         "SearchText", "", "CategoryID", 0&, _
                         "StatusFilter", "", "IncludeArchived", True)

    Do While Not rs.EOF
        If CLng(rs!DocumentID) = mDocumentID Then
            Me!txtCode.Value = rs!DocumentCode
            Me!txtTitle.Value = rs!DocumentTitle
            Me!txtKeywords.Value = Nz(rs!Keywords, "")
            UiSelectById Me!cboCategory, CLng(rs!CategoryID)
            Me!txtReviewDue.Value = Format$(Nz(rs!ReviewDueDate, Date), "yyyy-mm-dd")
            Me!chkArchived.Value = (rs!IsArchived = True)
            Me!lblHeader.Caption = rs!DocumentCode & " - " & rs!DocumentTitle
            Me!lblVersion.Caption = Nz(rs!CurrentVersion, "-")
            Me!lblVersionStatus.Caption = Nz(rs!CurrentStatus, "Draft")
            If Not IsNull(rs!VersionID) Then mVersionID = CLng(rs!VersionID)
            rs.Close
            Exit Sub
        End If
        rs.MoveNext
    Loop
    rs.Close

    Me!lblStatus.Caption = "The selected document is no longer available."
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The document could not be loaded: " & Err.Description
End Sub

Private Sub LoadVersions()

    On Error GoTo Failed
    UiFillList Me!lstVersions, QUERY_DOCUMENT_VERSIONS, _
               "VersionID;VersionNumber;VersionStatus;CreatedAt;CreatedByName;ReviewedByName", _
               "DocumentID", mDocumentID
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The version history could not be loaded: " & Err.Description
End Sub

Private Sub cmdSave_Click()

    Dim rs As DAO.Recordset
    Dim dueDate As Variant
    Dim title As String
    Dim keywords As String

    If mDocumentID <= 0 Then Exit Sub

    title = UiText(Me!txtTitle.Value)
    If Len(title) = 0 Or Len(title) > 200 Then
        Me!lblStatus.Caption = "The title is required and cannot exceed 200 characters."
        Exit Sub
    End If

    keywords = UiText(Me!txtKeywords.Value)
    If Len(keywords) > 500 Then
        Me!lblStatus.Caption = "Keywords cannot exceed 500 characters."
        Exit Sub
    End If

    dueDate = UiDateOrNull(Me!txtReviewDue.Value)
    If IsEmpty(dueDate) Then
        Me!lblStatus.Caption = "The review date is not a valid date."
        Exit Sub
    End If

    On Error GoTo Failed
    Set rs = CurrentDb.OpenRecordset("tblDocuments", dbOpenDynaset)
    rs.FindFirst "DocumentID = " & mDocumentID
    If rs.NoMatch Then
        Me!lblStatus.Caption = "The document row was not found."
        rs.Close
        Exit Sub
    End If

    rs.Edit
    rs!DocumentTitle = title
    rs!Keywords = keywords
    If Not IsNull(Me!cboCategory.Value) Then rs!CategoryID = CLng(Me!cboCategory.Value)
    If IsNull(dueDate) Then
        rs!ReviewDueDate = Null
    Else
        rs!ReviewDueDate = CDate(dueDate)
    End If
    rs!IsArchived = (Nz(Me!chkArchived.Value, False) = True)
    rs!UpdatedAt = Now
    rs.Update
    rs.Close

    WriteAuditEntry ACTION_UPDATE, "tblDocuments", mDocumentID, _
        "Document fields updated."
    Me!lblStatus.Caption = "Document saved."
    LoadVersions
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The document could not be saved: " & Err.Description
End Sub

Private Sub cmdNewVersion_Click()

    Dim summary As String

    If mDocumentID <= 0 Then Exit Sub

    summary = Trim$(InputBox("Change summary for the new draft version:", "New version"))
    If Len(summary) = 0 Then Exit Sub

    CreateVersion summary
End Sub

Private Sub CreateVersion(ByVal Summary As String)

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim major As Long
    Dim minor As Long

    On Error GoTo Failed

    Set db = CurrentDb
    Set rs = UiOpenQuery("qryNextVersionNumber", "DocumentID", mDocumentID)
    If rs.EOF Then
        major = 1
        minor = 0
    Else
        major = CLng(Nz(rs!MaxMajor, 0))
        minor = CLng(Nz(rs!MaxMinor, 0)) + 1
    End If
    rs.Close

    Set rs = db.OpenRecordset("tblDocumentVersions", dbOpenDynaset)
    rs.AddNew
    rs!DocumentID = mDocumentID
    rs!MajorVersion = major
    rs!MinorVersion = minor
    rs!VersionStatus = "Draft"
    rs!VersionTitle = UiText(Me!txtTitle.Value)
    rs!ChangeSummary = Summary
    rs!StorageType = "InlineText"
    rs!CreatedByID = FirstTechnicianID()
    rs!CreatedAt = Now
    rs!IsCurrentPublished = False
    rs.Update
    rs.Close

    WriteAuditEntry ACTION_CREATE, "tblDocumentVersions", mDocumentID, _
        "Draft version " & major & "." & minor & " created."
    Me!lblStatus.Caption = "Draft version " & major & "." & minor & " created."
    LoadVersions
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The new version could not be created: " & Err.Description
End Sub

Private Function FirstTechnicianID() As Long

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_LOOKUP_TECHNICIANS, "IncludeInactive", False)
    If rs.EOF Then
        FirstTechnicianID = 0
    Else
        FirstTechnicianID = CLng(rs!TechnicianID)
    End If
    rs.Close
    Exit Function

Failed:
    FirstTechnicianID = 0
End Function

Private Sub cmdReadContent_Click()

    Dim versionID As Long

    If mDocumentID <= 0 Then
        Me!lblStatus.Caption = "No document is open."
        Exit Sub
    End If

    versionID = UiSelectedId(Me!lstVersions, 0)
    If versionID <= 0 Then versionID = mVersionID
    If versionID <= 0 Then
        Me!lblStatus.Caption = "Select a version to read."
        Exit Sub
    End If

    OpenDocumentReader mDocumentID, versionID, Me.Name
End Sub

Private Sub cmdPromote_Click()

    Dim versionID As Long
    Dim reason As String

    versionID = UiSelectedId(Me!lstVersions, 0)
    If versionID <= 0 Then
        Me!lblStatus.Caption = "Select a version from the history first."
        Exit Sub
    End If

    If Not PromoteVersion(versionID, reason) Then
        Me!lblStatus.Caption = reason
        Exit Sub
    End If

    Me!lblStatus.Caption = "Version promoted to current published."
    LoadDocument
    LoadVersions
End Sub

Private Sub cmdBack_Click()
    DoCmd.OpenForm "frmDocuments", acNormal
    DoCmd.Close acForm, Me.Name, acSaveNo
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

Private Sub cmdSettings_Click()
    OpenSettings
End Sub
