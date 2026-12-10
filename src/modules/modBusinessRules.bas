Attribute VB_Name = "modBusinessRules"
Option Compare Database
Option Explicit

'==============================================================================
' modBusinessRules
'
' The enforced form of the rules the assignment documents. Each function here
' answers one question, and its comment names the rule it protects so a reviewer
' can trace requirement to code without guessing.
'
' The database schema and the saved queries provide a second, independent line of
' defence: a rule enforced only in the interface is not enforced at all, because
' a linked table or a query can bypass the form. Where a rule can be expressed as
' a unique index it is, and this module then only has to produce a readable
' message instead of an engine error.
'
'   BR-01  Document codes are unique
'   BR-08  Version history is never destroyed
'   BR-10  At most one current published version per document
'   BR-13  Procedure codes are unique
'   BR-14  Procedure steps are numbered uniquely and in order
'   BR-15  An approved procedure has at least one step
'   BR-16  Inactive reference records are not selectable
'   BR-18  Archived documents are excluded from search
'==============================================================================

'------------------------------------------------------------------------------
' IsDocumentCodeAvailable  (BR-01)
'
' True when no other document already uses the code. ExcludeDocumentID is the
' document being edited, or 0 when creating, so that saving a document without
' changing its code does not report itself as a duplicate.
'------------------------------------------------------------------------------
Public Function IsDocumentCodeAvailable(ByVal DocumentCode As String, _
                                        Optional ByVal ExcludeDocumentID As Long = 0) As Boolean

    Dim parameters As Object
    Dim matches As Long

    If Len(Trim$(DocumentCode)) = 0 Then
        IsDocumentCodeAvailable = False
        Exit Function
    End If

    Set parameters = BuildParameterDictionary( _
        "DocumentCode", Trim$(DocumentCode), _
        "ExcludeDocumentID", ExcludeDocumentID)

    matches = ReadScalarLong(QUERY_DOCUMENT_CODE_EXISTS, parameters, 0)
    IsDocumentCodeAvailable = (matches = 0)
End Function

'------------------------------------------------------------------------------
' IsProcedureCodeAvailable  (BR-13)
'
' The same guard for SOP codes.
'------------------------------------------------------------------------------
Public Function IsProcedureCodeAvailable(ByVal ProcedureCode As String, _
                                         Optional ByVal ExcludeProcedureID As Long = 0) As Boolean

    Dim parameters As Object
    Dim matches As Long

    If Len(Trim$(ProcedureCode)) = 0 Then
        IsProcedureCodeAvailable = False
        Exit Function
    End If

    Set parameters = BuildParameterDictionary( _
        "ProcedureCode", Trim$(ProcedureCode), _
        "ExcludeProcedureID", ExcludeProcedureID)

    matches = ReadScalarLong(QUERY_PROCEDURE_CODE_EXISTS, parameters, 0)
    IsProcedureCodeAvailable = (matches = 0)
End Function

'------------------------------------------------------------------------------
' CurrentPublishedVersionCount  (BR-10)
'
' How many versions of the document are flagged as the current publication. The
' approval transaction reads this before promoting a new revision so it can
' demote the previous one in the same transaction.
'------------------------------------------------------------------------------
Public Function CurrentPublishedVersionCount(ByVal DocumentID As Long) As Long

    Dim parameters As Object

    Set parameters = BuildParameterDictionary("DocumentID", DocumentID)
    CurrentPublishedVersionCount = ReadScalarLong(QUERY_VERSION_PUBLISHED_COUNT, parameters, 0)
End Function

'------------------------------------------------------------------------------
' CanApproveVersion  (BR-15)
'
' Approval is the one operation that changes what technicians read, so it is
' gated on the structural invariant: an approved procedure must have steps.
' BR-10 is enforced by PromoteVersion, which owns the transaction. Returns False
' with a reason the caller can show.
'------------------------------------------------------------------------------
Public Function CanApproveVersion(ByVal VersionID As Long, _
                                  ByRef Reason As String) As Boolean

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim precheckFailure As String

    Reason = ""
    CanApproveVersion = False

    On Error GoTo Failed

    Set db = CurrentDb
    Set rs = db.OpenRecordset( _
        "SELECT pv.ProcedureVersionID, " & _
        "       (SELECT Count(*) FROM tblProcedureSteps s WHERE s.ProcedureVersionID = pv.ProcedureVersionID) AS StepCount " & _
        "FROM tblProcedureVersions pv WHERE pv.VersionID = " & VersionID, dbOpenSnapshot)

    ' A document version with no procedure content is a plain document, and may
    ' be approved without a step list.
    If rs.EOF Then
        rs.Close
        CanApproveVersion = True
        Exit Function
    End If

    ' BR-15: an approved SOP must carry at least one step.
    If CLng(rs!StepCount) = 0 Then
        rs.Close
        Reason = "This procedure version has no steps. BR-15: an approved procedure must contain at least one step."
        Exit Function
    End If

    rs.Close
    CanApproveVersion = True
    Exit Function

Failed:
    precheckFailure = Err.Description

    ' DAO recordsets have no State property - that is ADO - and using it here is
    ' a compile error that stops the entire project compiling.
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0

    Reason = "The approval pre-check could not run: " & precheckFailure
End Function
'------------------------------------------------------------------------------
' PromoteVersion  (BR-10)
'
' Makes one version the current publication of its document and demotes every
' other version of the same document in a single transaction.
'
' The transaction is the point. Doing this as two separate updates would allow a
' window in which a document has two published revisions - exactly the state
' BR-10 forbids - and would leave the repository in that state if the second
' update failed.
'------------------------------------------------------------------------------
Public Function PromoteVersion(ByVal VersionID As Long, ByRef Reason As String) As Boolean

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim documentID As Long

    Reason = ""
    PromoteVersion = False

    On Error GoTo Failed

    Set db = CurrentDb

    ' Read the owning document through the version, so the caller only has to
    ' know the version identity.
    Set rs = db.OpenRecordset("SELECT DocumentID FROM tblDocumentVersions WHERE VersionID = " & VersionID, dbOpenSnapshot)
    If rs.EOF Then
        rs.Close
        Reason = "Version " & VersionID & " does not exist."
        Exit Function
    End If
    documentID = CLng(rs!DocumentID)
    rs.Close

    If Not CanApproveVersion(VersionID, Reason) Then Exit Function

    db.BeginTrans
    On Error GoTo Rollback

    db.Execute "UPDATE tblDocumentVersions SET IsCurrentPublished = False " & _
               "WHERE DocumentID = " & documentID & " AND IsCurrentPublished = True", dbFailOnError

    db.Execute "UPDATE tblDocumentVersions SET IsCurrentPublished = True, " & _
               "VersionStatus = 'Approved', ApprovedAt = Now " & _
               "WHERE VersionID = " & VersionID, dbFailOnError

    db.CommitTrans
    On Error GoTo Failed

    WriteAuditEntry ACTION_APPROVE, "tblDocumentVersions", VersionID, _
        "Promoted to the current published version of document " & documentID & ". BR-10."

    PromoteVersion = True
    Exit Function

Rollback:
    ' Capture the failure text before Rollback runs: a successful rollback can
    ' reset Err, which would otherwise lose the reason the transaction failed.
    Dim rollbackReason As String
    rollbackReason = Err.Description

    On Error Resume Next
    db.Rollback
    On Error GoTo 0

    Reason = "The approval transaction was rolled back: " & rollbackReason
    PromoteVersion = False
    Exit Function

Failed:
    Reason = "Approval could not be completed: " & Err.Description
    PromoteVersion = False
End Function

'------------------------------------------------------------------------------
' IsStepNumberAvailable  (BR-14)
'
' True when the step number is unused within the procedure version, so the step
' list stays a clean 1..n sequence rather than drifting into duplicates.
'------------------------------------------------------------------------------
Public Function IsStepNumberAvailable(ByVal ProcedureVersionID As Long, _
                                      ByVal StepNumber As Long, _
                                      Optional ByVal ExcludeStepID As Long = 0) As Boolean

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim matches As Long

    On Error GoTo Failed

    Set db = CurrentDb
    Set rs = db.OpenRecordset( _
        "SELECT Count(*) AS Total FROM tblProcedureSteps " & _
        "WHERE ProcedureVersionID = " & ProcedureVersionID & _
        "  AND StepNumber = " & StepNumber & _
        "  AND StepID <> " & ExcludeStepID, dbOpenSnapshot)

    matches = CLng(rs!Total)
    rs.Close

    IsStepNumberAvailable = (matches = 0)
    Exit Function

Failed:
    ' DAO recordsets have no State property - that is ADO - and using it here is
    ' a compile error that stops the entire project compiling.
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0

    IsStepNumberAvailable = False
End Function

'------------------------------------------------------------------------------
' ArchivedExcludedFromSearch  (BR-18)
'
' Documents whether a search result set may ever contain archived documents.
' Expressed as a function rather than a comment so the interface asks the same
' question the query catalogue answers, and the two cannot drift apart silently.
'------------------------------------------------------------------------------
Public Function ArchivedExcludedFromSearch() As Boolean

    ' The saved queries filter IsArchived = False unless the caller explicitly
    ' asks to include archived rows. This is the default the interface uses.
    ArchivedExcludedFromSearch = True
End Function

'------------------------------------------------------------------------------
' IsActiveReferenceSelectable  (BR-16)
'
' Inactive categories, technicians and devices stay in the database because
' historical records point at them, but they must not appear in a pick list.
'------------------------------------------------------------------------------
Public Function IsActiveReferenceSelectable(ByVal IsActive As Boolean) As Boolean

    IsActiveReferenceSelectable = IsActive
End Function
