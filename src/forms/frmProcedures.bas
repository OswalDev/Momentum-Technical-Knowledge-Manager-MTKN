Option Compare Database
Option Explicit

'==============================================================================
' frmProcedures - the SOP register.
'
' The list is filled from qryProceduresList, which already returns the current
' published version and its step/device coverage for every procedure. The
' selected row drives detail navigation through TempVars.
'==============================================================================

Private Sub Form_Load()

    Me!lstProcedures.ColumnCount = 10
    ' Ten columns have to fit inside the list's 14000 twips (24.7cm).
    Me!lstProcedures.ColumnWidths = "0cm;2.4cm;7cm;3.2cm;1.6cm;2.2cm;1.4cm;1.4cm;1.8cm;3cm"
    UiListHeaders Me!lstProcedures, _
                  ";Code;Title;Category;Version;Status;Steps;Devices;Minutes;Author", _
                  "lstProceduresHead"
    Me!lstProcedures.BoundColumn = 1
    RefreshProcedures
End Sub

Private Sub RefreshProcedures()

    Dim categoryID As Long
    Dim statusFilter As String
    Dim includeInactive As Boolean

    If IsNull(Me!cboCategory.Value) Then categoryID = 0 Else categoryID = CLng(Me!cboCategory.Value)
    If IsNull(Me!cboStatus.Value) Then statusFilter = "" Else statusFilter = CStr(Me!cboStatus.Value)
    includeInactive = (Nz(Me!chkIncludeInactive.Value, False) = True)

    On Error GoTo Failed

    UiFillList Me!lstProcedures, QUERY_PROCEDURES_LIST, _
               "ProcedureID;ProcedureCode;DocumentTitle;CategoryName;VersionNumber;VersionStatus;StepCount;DeviceCount;EstimatedMinutes;AuthorName", _
               "SearchText", UiText(Me!txtSearch.Value), _
               "CategoryID", categoryID, _
               "StatusFilter", statusFilter, _
               "IncludeInactive", includeInactive

    Me!lblCount.Caption = Me!lstProcedures.ListCount & " procedure(s)"
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The register could not be loaded: " & Err.Description
End Sub

Private Sub cmdSearch_Click()
    RefreshProcedures
End Sub

Private Sub cboCategory_AfterUpdate()
    RefreshProcedures
End Sub

Private Sub cboStatus_AfterUpdate()
    RefreshProcedures
End Sub

Private Sub chkIncludeInactive_AfterUpdate()
    RefreshProcedures
End Sub

Private Sub lstProcedures_DblClick(Cancel As Integer)
    OpenSelectedProcedure
End Sub

Private Sub cmdOpen_Click()
    OpenSelectedProcedure
End Sub

Private Sub OpenSelectedProcedure()

    Dim procedureID As Long

    procedureID = UiSelectedId(Me!lstProcedures, 0)
    If procedureID <= 0 Then
        Me!lblStatus.Caption = "Select a procedure from the list first."
        Exit Sub
    End If

    TempVars.Add "mtkmProcedureID", procedureID
    DoCmd.OpenForm "frmProcedureDetails", acNormal
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub

Private Sub cmdNew_Click()

    Dim procedureCode As String
    Dim documentTitle As String
    Dim documentID As Long
    Dim categoryID As Long
    Dim technicianID As Long

    On Error GoTo Cancelled

    procedureCode = Trim$(InputBox("SOP code (BR-13 keeps it unique):", "New procedure"))
    If Len(procedureCode) = 0 Then Exit Sub
    If Not IsProcedureCodeAvailable(procedureCode) Then
        Me!lblStatus.Caption = "Procedure code '" & procedureCode & "' is already in use."
        Exit Sub
    End If

    documentTitle = Trim$(InputBox("Procedure title:", "New procedure"))
    If Len(documentTitle) = 0 Then Exit Sub

    If Not ResolveNewReferences(categoryID, technicianID) Then
        Me!lblStatus.Caption = "Categories, technicians and the SOP document type must exist first."
        Exit Sub
    End If

    documentID = CreateProcedureIdentity(procedureCode, documentTitle, categoryID, technicianID)
    If documentID = 0 Then Exit Sub

    Me!lblStatus.Caption = "Procedure " & procedureCode & " created."
    RefreshProcedures
    Exit Sub

Cancelled:
    Exit Sub
End Sub

Private Function ResolveNewReferences(ByRef CategoryID As Long, ByRef TechnicianID As Long) As Boolean

    Dim rs As DAO.Recordset

    ResolveNewReferences = False
    CategoryID = 0
    TechnicianID = 0

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_LOOKUP_CATEGORIES, "IncludeInactive", False)
    If rs.EOF Then GoTo CleanFail
    CategoryID = CLng(rs!CategoryID)
    rs.Close

    Set rs = UiOpenQuery(QUERY_LOOKUP_TECHNICIANS, "IncludeInactive", False)
    If rs.EOF Then GoTo CleanFail
    TechnicianID = CLng(rs!TechnicianID)
    rs.Close

    ResolveNewReferences = True
    Exit Function

CleanFail:
    On Error Resume Next
    rs.Close
    On Error GoTo 0
    Exit Function

Failed:
    On Error Resume Next
    rs.Close
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' CreateProcedureIdentity
'
' One transaction creates the document, its first version, the procedure row
' and the structured SOP content row. Without the procedure content the
' version cannot be published: CanApproveVersion requires at least one step,
' and steps belong to a procedure version.
'------------------------------------------------------------------------------
Private Function CreateProcedureIdentity(ByVal ProcedureCode As String, ByVal DocumentTitle As String, _
                                         ByVal CategoryID As Long, ByVal TechnicianID As Long) As Long

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim documentID As Long
    Dim versionID As Long
    Dim procedureID As Long

    On Error GoTo Failed

    Set db = CurrentDb
    db.BeginTrans

    Set rs = db.OpenRecordset("tblDocuments", dbOpenDynaset)
    rs.AddNew
    rs!DocumentCode = Left$(ProcedureCode, 40)
    rs!DocumentTitle = Left$(DocumentTitle, 200)
    rs!DocumentType = "Standard Operating Procedure"
    rs!CategoryID = CategoryID
    rs!AuthorID = TechnicianID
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
    rs!CreatedByID = TechnicianID
    rs!CreatedAt = Now
    rs!IsCurrentPublished = False
    rs.Update
    rs.Bookmark = rs.LastModified
    versionID = CLng(rs!VersionID)
    rs.Close

    Set rs = db.OpenRecordset("tblProcedures", dbOpenDynaset)
    rs.AddNew
    rs!DocumentID = documentID
    rs!ProcedureCode = Left$(ProcedureCode, 40)
    rs!CreatedAt = Now
    rs!IsActive = True
    rs.Update
    rs.Bookmark = rs.LastModified
    procedureID = CLng(rs!ProcedureID)
    rs.Close

    Set rs = db.OpenRecordset("tblProcedureVersions", dbOpenDynaset)
    rs.AddNew
    rs!ProcedureID = procedureID
    rs!VersionID = versionID
    rs!EstimatedMinutes = 30
    rs.Update
    rs.Close

    db.CommitTrans

    WriteAuditEntry ACTION_CREATE, "tblProcedures", procedureID, _
        "Procedure " & ProcedureCode & " created with draft version 1.0."
    CreateProcedureIdentity = documentID
    Exit Function

Failed:
    On Error Resume Next
    db.Rollback
    On Error GoTo 0
    CreateProcedureIdentity = 0
    Me!lblStatus.Caption = "The procedure could not be created: " & Err.Description
End Function

Private Sub cmdExport_Click()
    OpenReports
End Sub

Private Sub cmdDashboard_Click()
    OpenDashboard
End Sub

Private Sub cmdDocuments_Click()
    OpenDocuments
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
