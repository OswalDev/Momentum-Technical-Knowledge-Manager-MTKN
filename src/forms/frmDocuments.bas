Option Compare Database
Option Explicit

'==============================================================================
' frmDocuments - the document register.
'
' The grid is unbound: a value-list list box is filled from qryDocumentsList,
' so the screen shows exactly what the saved query returns and cannot be
' filtered by hand-built SQL. Writes go through DAO recordsets on the two
' tables that own document identity and its first version.
'==============================================================================

Private mCurrentDocumentID As Long

Private Sub Form_Load()

    LoadCategories
    LoadStatuses
    Me!lstDocuments.ColumnCount = 8
    ' The widths must fit inside the list's own width (14000 twips = 24.7cm);
    ' a total wider than the control pushes the last columns out of sight.
    Me!lstDocuments.ColumnWidths = "0cm;2.8cm;7.2cm;3.6cm;1.8cm;2.2cm;3.4cm;2.2cm"
    Me!lstDocuments.BoundColumn = 1
    UiListHeaders Me!lstDocuments, _
                  ";Code;Title;Category;Version;Status;Author;Review due", "lstDocumentsHead"
    RefreshDocuments
End Sub

Private Sub LoadCategories()

    Dim includeInactive As Boolean

    includeInactive = (Nz(Me!chkIncludeArchived.Value, False) = True)
    UiFillCombo Me!cboCategory, QUERY_LOOKUP_CATEGORIES, _
                "CategoryID;CategoryName", "IncludeInactive", includeInactive
    Me!cboCategory.ColumnCount = 2
    Me!cboCategory.ColumnWidths = "0cm;6cm"
    Me!cboCategory.BoundColumn = 1
    Me!cboCategory.Value = Null
End Sub

Private Sub LoadStatuses()

    UiFillCombo Me!cboStatus, QUERY_LOOKUP_VERSION_STATUSES, "VersionStatus"
    Me!cboStatus.ColumnCount = 1
    Me!cboStatus.Value = Null
End Sub

Private Sub RefreshDocuments()

    Dim categoryID As Long
    Dim statusFilter As String
    Dim includeArchived As Boolean

    If IsNull(Me!cboCategory.Value) Then categoryID = 0 Else categoryID = CLng(Me!cboCategory.Value)
    If IsNull(Me!cboStatus.Value) Then statusFilter = "" Else statusFilter = CStr(Me!cboStatus.Value)
    includeArchived = (Nz(Me!chkIncludeArchived.Value, False) = True)

    On Error GoTo Failed

    UiFillList Me!lstDocuments, QUERY_DOCUMENTS_LIST, _
               "DocumentID;DocumentCode;DocumentTitle;CategoryName;CurrentVersion;CurrentStatus;AuthorName;ReviewDueDate", _
               "SearchText", UiText(Me!txtSearch.Value), _
               "CategoryID", categoryID, _
               "StatusFilter", statusFilter, _
               "IncludeArchived", includeArchived

    Me!lblCount.Caption = Me!lstDocuments.ListCount & " document(s)"
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The register could not be loaded: " & Err.Description
End Sub

Private Sub cmdSearch_Click()
    RefreshDocuments
End Sub

Private Sub cmdRefresh_Click()
    RefreshDocuments
End Sub

Private Sub cboCategory_AfterUpdate()
    RefreshDocuments
End Sub

Private Sub cboStatus_AfterUpdate()
    RefreshDocuments
End Sub

Private Sub chkIncludeArchived_AfterUpdate()
    RefreshDocuments
End Sub

Private Sub lstDocuments_DblClick(Cancel As Integer)
    OpenSelectedDocument
End Sub

Private Sub cmdOpen_Click()
    OpenSelectedDocument
End Sub

Private Sub cmdRead_Click()

    Dim documentID As Long
    Dim versionID As Long
    Dim rs As DAO.Recordset

    documentID = UiSelectedId(Me!lstDocuments, 0)
    If documentID <= 0 Then
        Me!lblStatus.Caption = "Select a document from the list first."
        Exit Sub
    End If

    On Error GoTo Failed

    ' The reader opens the published revision when the document has one, because
    ' that is the text people are expected to follow. A document that was never
    ' published falls back to its newest revision, so a draft can still be read.
    Set rs = UiOpenQuery(QUERY_DOCUMENT_CURRENT_PUBLISHED, "DocumentID", documentID)
    If Not rs.EOF Then versionID = CLng(rs!VersionID)
    rs.Close

    If versionID <= 0 Then
        Set rs = UiOpenQuery(QUERY_DOCUMENT_VERSIONS, "DocumentID", documentID)
        If rs.EOF Then
            Me!lblStatus.Caption = "The selected document has no versions to read."
            rs.Close
            Exit Sub
        End If
        versionID = CLng(rs!VersionID)
        rs.Close
    End If

    OpenDocumentReader documentID, versionID, Me.Name
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The document could not be opened for reading: " & Err.Description
End Sub

Private Sub OpenSelectedDocument()

    Dim documentID As Long

    documentID = UiSelectedId(Me!lstDocuments, 0)
    If documentID <= 0 Then
        Me!lblStatus.Caption = "Select a document from the list first."
        Exit Sub
    End If
    OpenDocumentDetails documentID, Me.Name
End Sub

Private Sub cmdNew_Click()

    If Me!lstDocuments.ListCount < 0 Then
        Me!lblStatus.Caption = "The register is not loaded."
        Exit Sub
    End If

    CreateNewDocument
End Sub

'------------------------------------------------------------------------------
' CreateNewDocument
'
' The dialog is deliberately compact: identity and classification. The content
' itself is written as the first version, because a document without a version
' has no workflow state and cannot be approved.
'------------------------------------------------------------------------------
Private Sub CreateNewDocument()

    Dim documentCode As String
    Dim documentTitle As String
    Dim documentType As String
    Dim categoryID As Long
    Dim authorID As Long

    On Error GoTo Cancelled

    documentCode = Trim$(InputBox("Document code (BR-01 keeps it unique):", "New document"))
    If Len(documentCode) = 0 Then Exit Sub

    If Not IsDocumentCodeAvailable(documentCode) Then
        Me!lblStatus.Caption = "Document code '" & documentCode & "' is already in use."
        Exit Sub
    End If

    documentTitle = Trim$(InputBox("Document title:", "New document"))
    If Len(documentTitle) = 0 Then Exit Sub
    If Len(documentTitle) > 200 Then
        Me!lblStatus.Caption = "The document title cannot exceed 200 characters."
        Exit Sub
    End If

    documentType = "Reference"
    categoryID = FirstCategoryID()
    authorID = FirstTechnicianID()

    If categoryID = 0 Or authorID = 0 Then
        Me!lblStatus.Caption = "Categories and technicians must exist before a document can be created."
        Exit Sub
    End If

    InsertDocument documentCode, documentTitle, documentType, categoryID, authorID
    RefreshDocuments
    Exit Sub

Cancelled:
    Exit Sub
End Sub

Private Function FirstCategoryID() As Long

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_LOOKUP_CATEGORIES, "IncludeInactive", False)
    If rs.EOF Then
        FirstCategoryID = 0
    Else
        FirstCategoryID = CLng(rs!CategoryID)
    End If
    rs.Close
    Exit Function

Failed:
    FirstCategoryID = 0
End Function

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

'------------------------------------------------------------------------------
' InsertDocument
'
' One transaction: document identity plus the initial draft version. A document
' without a version has no workflow state, so the two inserts belong together.
'------------------------------------------------------------------------------
Private Sub InsertDocument(ByVal DocumentCode As String, ByVal DocumentTitle As String, _
                           ByVal DocumentType As String, ByVal CategoryID As Long, ByVal AuthorID As Long)

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim documentID As Long

    On Error GoTo Failed

    Set db = CurrentDb
    db.BeginTrans

    Set rs = db.OpenRecordset("tblDocuments", dbOpenDynaset)
    rs.AddNew
    rs!DocumentCode = Left$(DocumentCode, 40)
    rs!DocumentTitle = Left$(DocumentTitle, 200)
    rs!DocumentType = DocumentType
    rs!CategoryID = CategoryID
    rs!AuthorID = AuthorID
    rs!ReviewDueDate = DateAdd("d", 180, Date)
    rs!IsArchived = False
    rs!CreatedAt = Now
    rs.Update
    rs.Bookmark = rs.LastModified
    documentID = CLng(rs!DocumentID)
    rs.Close

    Set rs = db.OpenRecordset("tblDocumentVersions", dbOpenDynaset)
    rs.AddNew
    rs!DocumentID = documentID
    rs!MajorVersion = 1
    rs!MinorVersion = 0
    rs!VersionStatus = "Draft"
    rs!VersionTitle = Left$(DocumentTitle, 200)
    rs!StorageType = "InlineText"
    rs!CreatedByID = AuthorID
    rs!CreatedAt = Now
    rs!IsCurrentPublished = False
    rs.Update
    rs.Close

    db.CommitTrans

    WriteAuditEntry ACTION_CREATE, "tblDocuments", documentID, _
        "Document " & DocumentCode & " created with draft version 1.0."
    Me!lblStatus.Caption = "Document " & DocumentCode & " created."
    Exit Sub

Failed:
    On Error Resume Next
    db.Rollback
    On Error GoTo 0
    Me!lblStatus.Caption = "The document could not be created: " & Err.Description
End Sub

Private Sub cmdNavigateToDocuments_Click()
    Me!lstDocuments.SetFocus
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

Private Sub cmdDashboard_Click()
    OpenDashboard
End Sub

Private Sub lstDocuments_DblClick_Safe()
    OpenSelectedDocument
End Sub
