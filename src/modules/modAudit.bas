Attribute VB_Name = "modAudit"
Option Compare Database
Option Explicit

'==============================================================================
' modAudit
'
' Writes the audit trail. Every state change in this application goes through
' WriteAuditEntry, including failed attempts, so the log answers "who did what,
' when, and did it succeed" for every rule-bearing operation.
'
' The log deliberately has no foreign key to the entity it describes. An audit
' entry must outlive the logical archiving of its subject, and must be able to
' name entity kinds that own no table of their own (Settings, Import). That
' omission is recorded in database/relationships/relationships.psd1.
'
' Writing to the log must never abort the operation being logged: a failure to
' audit is reported, not raised, because losing the log entry is less damaging
' than rolling back a legitimate change the user asked for.
'==============================================================================

Public Const ACTION_CREATE As String = "Create"
Public Const ACTION_UPDATE As String = "Update"
Public Const ACTION_ARCHIVE As String = "Archive"
Public Const ACTION_APPROVE As String = "Approve"
Public Const ACTION_LINK As String = "Link"
Public Const ACTION_IMPORT As String = "Import"
Public Const ACTION_SEARCH As String = "Search"
Public Const ACTION_LOGIN As String = "Startup"

'------------------------------------------------------------------------------
' CurrentWindowsUser
'
' The identity recorded in the log. The application has no login of its own by
' design: which technician a record is attributed to is a data decision, while
' who actually performed the action is a Windows fact.
'------------------------------------------------------------------------------
Public Function CurrentWindowsUser() As String

    Dim userName As String

    userName = Environ$("USERNAME")
    If Len(userName) = 0 Then userName = "unknown"
    CurrentWindowsUser = userName
End Function

'------------------------------------------------------------------------------
' WriteAuditEntry
'
' Appends one row to tblAuditLog.
'
' EntityID may be 0 for entity kinds without a numeric identity, such as
' Settings, where the details column carries the key instead.
'
' This is a Sub, not a Function: a caller is never asked to branch on whether
' the audit write succeeded, because the operation has already happened by then.
' A failure is reported to the Immediate window and the caller continues.
'------------------------------------------------------------------------------
Public Sub WriteAuditEntry( _
    ByVal ActionType As String, _
    ByVal EntityName As String, _
    ByVal EntityID As Long, _
    ByVal ActionDetails As String)

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim failureReason As String

    On Error GoTo Failed

    Set db = CurrentDb
    Set rs = db.OpenRecordset("tblAuditLog", dbOpenDynaset, dbAppendOnly)

    rs.AddNew
    rs!WindowsUser = CurrentWindowsUser()
    rs!ActionType = Left$(ActionType, 40)
    rs!EntityName = Left$(EntityName, 60)
    If EntityID > 0 Then rs!EntityID = EntityID
    rs!ActionDetails = Left$(ActionDetails, 2000)
    rs!CreatedAt = Now
    rs.Update

    rs.Close
    Exit Sub

Failed:
    ' Capture the message first: the close below runs under On Error Resume Next
    ' and would otherwise replace Err.
    failureReason = Err.Description

    ' DAO recordsets have no State property - that is ADO - and using it here is
    ' a compile error that stops the entire project compiling.
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0

    ' Deliberately swallowed: see the module header. The failure is visible in
    ' the Immediate window rather than interrupting the user's operation.
    Debug.Print "AUDIT FAILURE (" & ActionType & " " & EntityName & "): " & failureReason
End Sub

'------------------------------------------------------------------------------
' DescribeChange
'
' Builds the human-readable details string used by callers, keeping the wording
' consistent across screens.
'------------------------------------------------------------------------------
Public Function DescribeChange(ByVal FieldList As String, ByVal OldSummary As String, ByVal NewSummary As String) As String

    Dim details As String

    details = "Fields: " & FieldList & ". "
    If Len(OldSummary) > 0 Then details = details & "Before: " & OldSummary & ". "
    If Len(NewSummary) > 0 Then details = details & "After: " & NewSummary & "."

    DescribeChange = details
End Function
