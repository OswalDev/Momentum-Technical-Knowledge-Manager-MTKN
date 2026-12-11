Option Compare Database
Option Explicit

'==============================================================================
' frmReferenceCases - the Salesforce case register.
'
' The screen is read-only except for linking a case to a published SOP, which
' is the one write the knowledge-transfer process needs. Both the case list and
' the link list come from saved queries.
'==============================================================================

Private Sub Form_Load()

    Me!lstCases.ColumnCount = 9
    ' Nine columns, 14000 twips (24.7cm) of list width.
    Me!lstCases.ColumnWidths = "0cm;2.4cm;7cm;2.6cm;2.2cm;3.2cm;2.4cm;2.2cm;1.8cm"
    UiListHeaders Me!lstCases, _
                  ";Case;Subject;Status;Priority;Category;Created;Salesforce;SOPs", _
                  "lstCasesHead"
    Me!lstCases.BoundColumn = 1

    LoadFilters
    RefreshCases
    RefreshLinks
End Sub

'------------------------------------------------------------------------------
' LoadFilters
'
' Status and priority are vocabularies, not table rows, so they are filled from
' the saved queries rather than from DISTINCT over the cases: a filter has to
' offer every permitted value even when no case currently uses it.
'------------------------------------------------------------------------------
Private Sub LoadFilters()

    UiFillCombo Me!cboStatus, QUERY_LOOKUP_CASE_STATUSES, "CaseStatus"
    Me!cboStatus.Value = Null

    UiFillCombo Me!cboPriority, QUERY_LOOKUP_CASE_PRIORITIES, "CasePriority"
    Me!cboPriority.Value = Null
End Sub

Private Sub RefreshCases()

    On Error GoTo Failed

    UiFillList Me!lstCases, QUERY_CASES_LIST, _
               "ReferenceCaseID;CaseNumber;CaseSubject;CaseStatus;CasePriority;CategoryName;CreatedDate;SalesforceID;LinkedProcedureCount", _
               "SearchText", UiText(Me!txtSearch.Value), _
               "StatusFilter", UiText(Me!cboStatus.Value), _
               "PriorityFilter", UiText(Me!cboPriority.Value), _
               "CategoryID", 0&, _
               "IncludeArchived", (Nz(Me!chkIncludeArchived.Value, False) = True), _
               "LinkedOnly", (Nz(Me!chkLinkedOnly.Value, False) = True)

    Me!lblCount.Caption = Me!lstCases.ListCount & " case(s)"
    Me!lblStatus.Caption = ""
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The case register could not be loaded: " & Err.Description
End Sub

Private Sub cmdSearch_Click()
    RefreshCases
End Sub

Private Sub cboStatus_AfterUpdate()
    RefreshCases
End Sub

Private Sub cboPriority_AfterUpdate()
    RefreshCases
End Sub

Private Sub chkIncludeArchived_AfterUpdate()
    RefreshCases
End Sub

Private Sub chkLinkedOnly_AfterUpdate()
    RefreshCases
End Sub

Private Sub lstCases_AfterUpdate()
    RefreshLinks
End Sub

Private Sub lstCases_DblClick(Cancel As Integer)
    RefreshLinks
End Sub

Private Sub cmdLink_Click()
    LinkSelectedCase
End Sub

'------------------------------------------------------------------------------
' LinkSelectedCase
'
' The link must point at an exact procedure version, because that is what the
' case was actually resolved with. Only published versions are offered: an
' unapproved SOP is not knowledge yet.
'------------------------------------------------------------------------------
Private Sub LinkSelectedCase()

    Dim referenceCaseID As Long
    Dim procedureVersionID As Long
    Dim chosen As String

    referenceCaseID = UiSelectedId(Me!lstCases, 0)
    If referenceCaseID <= 0 Then
        Me!lblStatus.Caption = "Select a case from the list first."
        Exit Sub
    End If

    procedureVersionID = PickPublishedProcedureVersion()
    If procedureVersionID <= 0 Then Exit Sub

    If CaseAlreadyLinked(referenceCaseID, procedureVersionID) Then
        Me!lblStatus.Caption = "That procedure version is already linked to this case."
        Exit Sub
    End If

    chosen = Trim$(InputBox("Association notes (optional):", "Link SOP"))
    InsertCaseLink referenceCaseID, procedureVersionID, chosen
    RefreshLinks
End Sub

Private Function PickPublishedProcedureVersion() As Long

    Dim rs As DAO.Recordset
    Dim listing As String
    Dim prompt As String
    Dim selectedCode As String

    On Error GoTo Failed

    Set rs = UiOpenQuery("qryCurrentPublishedVersions")
    Do While Not rs.EOF
        listing = listing & rs!DocumentCode & " | " & rs!DocumentTitle & " | v" & rs!VersionNumber & vbCrLf
        rs.MoveNext
    Loop
    rs.Close

    If Len(listing) = 0 Then
        Me!lblStatus.Caption = "There is no published SOP to link yet."
        Exit Function
    End If

    prompt = "Published procedures:" & vbCrLf & listing & vbCrLf & _
             "Type the procedure code to link:"
    selectedCode = UCase$(Trim$(InputBox(prompt, "Link SOP")))
    If Len(selectedCode) = 0 Then Exit Function

    Set rs = UiOpenQuery("qryCurrentPublishedVersions")
    Do While Not rs.EOF
        If UCase$(CStr(rs!DocumentCode)) = selectedCode Then
            PickPublishedProcedureVersion = CLng(rs!VersionID)
            rs.Close
            Exit Function
        End If
        rs.MoveNext
    Loop
    rs.Close

    Me!lblStatus.Caption = "No published procedure has the code '" & selectedCode & "'."
    Exit Function

Failed:
    Me!lblStatus.Caption = "The published procedures could not be read: " & Err.Description
End Function

Private Function CaseAlreadyLinked(ByVal ReferenceCaseID As Long, ByVal VersionID As Long) As Boolean

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_CASE_PROCEDURES, "ReferenceCaseID", ReferenceCaseID)
    Do While Not rs.EOF
        If CLng(rs!VersionID) = VersionID Then
            CaseAlreadyLinked = True
            rs.Close
            Exit Function
        End If
        rs.MoveNext
    Loop
    rs.Close
    Exit Function

Failed:
    CaseAlreadyLinked = False
End Function

Private Sub InsertCaseLink(ByVal ReferenceCaseID As Long, ByVal VersionID As Long, ByVal Notes As String)

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim procedureVersionID As Long
    Dim technicianID As Long

    On Error GoTo Failed

    procedureVersionID = ProcedureVersionForDocumentVersion(VersionID)
    If procedureVersionID = 0 Then
        Me!lblStatus.Caption = "The selected document version has no SOP content to link."
        Exit Sub
    End If

    technicianID = CurrentTechnicianID()

    Set db = CurrentDb
    Set rs = db.OpenRecordset("tblCaseProcedures", dbOpenDynaset)
    rs.AddNew
    rs!ReferenceCaseID = ReferenceCaseID
    rs!ProcedureVersionID = procedureVersionID
    rs!AssociationNotes = Notes
    rs!LinkedAt = Now
    If technicianID > 0 Then rs!LinkedByID = technicianID
    rs.Update
    rs.Close

    WriteAuditEntry ACTION_LINK, "tblCaseProcedures", ReferenceCaseID, _
        "Linked procedure version " & VersionID & " to case " & ReferenceCaseID & ". BR-26."
    Me!lblStatus.Caption = "Procedure linked to the case."
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The link could not be saved: " & Err.Description
End Sub

Private Function ProcedureVersionForDocumentVersion(ByVal VersionID As Long) As Long

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_PROCEDURE_VERSION_EXISTS, "VersionID", VersionID)
    If rs.EOF Then
        ProcedureVersionForDocumentVersion = 0
    Else
        ProcedureVersionForDocumentVersion = CLng(rs!ProcedureVersionID)
    End If
    rs.Close
    Exit Function

Failed:
    ProcedureVersionForDocumentVersion = 0
End Function

Private Function CurrentTechnicianID() As Long

    Dim rs As DAO.Recordset
    Dim windowsUser As String

    On Error GoTo Failed
    windowsUser = Environ$("USERNAME")
    Set rs = UiOpenQuery(QUERY_LOOKUP_TECHNICIANS, "IncludeInactive", False)
    Do While Not rs.EOF
        If InStr(1, CStr(rs!FullName), windowsUser, vbTextCompare) > 0 Then
            CurrentTechnicianID = CLng(rs!TechnicianID)
            rs.Close
            Exit Function
        End If
        rs.MoveNext
    Loop
    rs.Close
    CurrentTechnicianID = 0
    Exit Function

Failed:
    CurrentTechnicianID = 0
End Function

Private Sub RefreshLinks()

    Dim referenceCaseID As Long

    referenceCaseID = UiSelectedId(Me!lstCases, 0)
    Me!lstLinked.RowSourceType = "Value List"
    Me!lstLinked.RowSource = ""
    Me!lstLinked.ColumnCount = 4
    Me!lstLinked.ColumnWidths = "3.2cm;8cm;2.4cm;3.4cm"
    UiListHeaders Me!lstLinked, "Code;Title;Version;Linked by", "lstLinkedHead"

    If referenceCaseID <= 0 Then Exit Sub

    On Error GoTo Failed
    UiFillList Me!lstLinked, QUERY_CASE_PROCEDURES, _
               "ProcedureCode;DocumentTitle;VersionNumber;LinkedByName", _
               "ReferenceCaseID", referenceCaseID
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The linked procedures could not be loaded: " & Err.Description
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

Private Sub cmdVersions_Click()
    OpenVersionControl
End Sub

Private Sub cmdReports_Click()
    OpenReports
End Sub

Private Sub cmdSettings_Click()
    OpenSettings
End Sub
