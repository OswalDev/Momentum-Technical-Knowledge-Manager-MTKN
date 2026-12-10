Attribute VB_Name = "modDashboard"
Option Compare Database
Option Explicit

'==============================================================================
' modDashboard
'
' Fills the dashboard from the single saved query qryDashboardCounters, which
' returns all nine indicators in one row. One round trip, one error path: a
' dashboard that fired nine separate queries would be nine chances to show a
' half-loaded screen.
'
' The Type below mirrors the query's SELECT list exactly and in the same order.
' When the query changes, this Type changes with it - the column names are
' referenced by name, not by index, so a reordered query fails loudly instead of
' silently displaying the wrong number under the wrong heading.
'==============================================================================

' Why the last LoadCounters call failed, for the screen to display. The form has
' a status label precisely so a failure is reported where the user is looking,
' instead of in a dialog that blocks the window it belongs to.
Public LastDashboardError As String

Public Type DashboardCounters
    TotalDocuments As Long
    PublishedDocuments As Long
    DraftDocuments As Long
    PendingReviewDocuments As Long
    ApprovedProcedures As Long
    ReferenceCases As Long
    LinkedCases As Long
    LastImportAt As Variant       ' Null when no import has ever run
    UpcomingReviews As Long
End Type

'------------------------------------------------------------------------------
' LoadCounters
'
' Reads the nine indicators. Returns True when the query produced a row.
' A failure leaves the caller's structure untouched so the screen can show the
' previous values with a warning rather than a grid of zeros, which would be a
' misleading statement about the repository.
'------------------------------------------------------------------------------
Public Function LoadCounters(ByRef Counters As DashboardCounters) As Boolean

    Dim rs As DAO.Recordset

    LoadCounters = False
    LastDashboardError = ""

    On Error GoTo Failed

    Set rs = OpenParameterisedQuery(QUERY_DASHBOARD_COUNTERS)
    If rs Is Nothing Then Exit Function

    If rs.EOF Then
        rs.Close
        Exit Function
    End If

    Counters.TotalDocuments = ToLong(rs.Fields("TotalDocuments").Value)
    Counters.PublishedDocuments = ToLong(rs.Fields("PublishedDocuments").Value)
    Counters.DraftDocuments = ToLong(rs.Fields("DraftDocuments").Value)
    Counters.PendingReviewDocuments = ToLong(rs.Fields("PendingReviewDocuments").Value)
    Counters.ApprovedProcedures = ToLong(rs.Fields("ApprovedProcedures").Value)
    Counters.ReferenceCases = ToLong(rs.Fields("ReferenceCases").Value)
    Counters.LinkedCases = ToLong(rs.Fields("LinkedCases").Value)
    Counters.LastImportAt = rs.Fields("LastImportAt").Value
    Counters.UpcomingReviews = ToLong(rs.Fields("UpcomingReviews").Value)

    rs.Close
    LoadCounters = True
    Exit Function

Failed:
    ' Read the message before touching anything else: the close below runs under
    ' On Error Resume Next and would otherwise overwrite Err.
    LastDashboardError = Err.Description
    Debug.Print "DASHBOARD LOAD FAILURE: " & LastDashboardError

    ' DAO recordsets have no State property - that belongs to ADO, and using it
    ' here is a compile error that stops the whole project compiling, which in
    ' turn makes every form that calls this function fail with a modal dialog.
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' ToLong
'
' A Count(*) subquery always returns a number, but Max(StartedAt) can be Null and
' an unconverted Null assigned to a Long raises. This keeps the conversion in one
' place rather than repeating an IIf at nine call sites.
'------------------------------------------------------------------------------
Private Function ToLong(ByVal Value As Variant) As Long

    If IsNull(Value) Then
        ToLong = 0
    Else
        ToLong = CLng(Value)
    End If
End Function

'------------------------------------------------------------------------------
' FormatLastImport
'
' Human-readable form of LastImportAt for the dashboard caption. A repository
' that has never been imported says so, rather than showing a blank where a date
' is expected.
'------------------------------------------------------------------------------
Public Function FormatLastImport(ByVal LastImportAt As Variant) As String

    If IsNull(LastImportAt) Then
        FormatLastImport = "No import has been recorded yet."
    Else
        FormatLastImport = "Last import: " & Format$(LastImportAt, "yyyy-mm-dd hh:nn")
    End If
End Function

'------------------------------------------------------------------------------
' RecordDashboardView
'
' The dashboard is the evidence that the audit trail is live: opening the
' application is an auditable event like any other.
'------------------------------------------------------------------------------
Public Sub RecordDashboardView()

    WriteAuditEntry ACTION_LOGIN, "frmDashboard", 0, _
        "Dashboard opened. " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "."

End Sub
