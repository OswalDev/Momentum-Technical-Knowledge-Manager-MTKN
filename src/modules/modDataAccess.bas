Attribute VB_Name = "modDataAccess"
Option Compare Database
Option Explicit

'==============================================================================
' modDataAccess
'
' The only place in the application that talks to Access data directly.
'
' Two rules hold everywhere in this project:
'
'   1. SQL is never assembled from concatenated user input. Every runtime query
'      is a saved QueryDef whose parameters are bound by name. This module is
'      the single place that binds them, so a missing binding is a compile-time
'      or first-call failure rather than a silent SQL injection path.
'
'   2. Recordsets are always closed. Every function here wraps its recordset in
'      an error handler that closes it before returning, because a leaked DAO
'      recordset keeps the database locked until Access is closed.
'==============================================================================

' QueryDef names. Referencing them through constants means a typo is caught by
' the compiler instead of producing an empty screen at run time.
Public Const QUERY_DASHBOARD_COUNTERS As String = "qryDashboardCounters"
Public Const QUERY_DASHBOARD_BY_CATEGORY As String = "qryDashboardDocumentsByCategory"
Public Const QUERY_DASHBOARD_STATUS As String = "qryDashboardStatusDistribution"
Public Const QUERY_DASHBOARD_RECENT As String = "qryDashboardRecentlyUpdated"
Public Const QUERY_DASHBOARD_REVIEWS As String = "qryDashboardUpcomingReviews"
Public Const QUERY_DOCUMENTS_LIST As String = "qryDocumentsList"
Public Const QUERY_DOCUMENT_VERSIONS As String = "qryDocumentVersions"
Public Const QUERY_DOCUMENT_VERSION_CONTENT As String = "qryDocumentVersionContent"
Public Const QUERY_DOCUMENT_CURRENT_PUBLISHED As String = "qryCurrentPublishedVersionOf"
Public Const QUERY_KNOWLEDGE_SEARCH As String = "qryKnowledgeBaseSearch"
Public Const QUERY_PROCEDURES_LIST As String = "qryProceduresList"
Public Const QUERY_PROCEDURE_DETAIL As String = "qryProcedureDetail"
Public Const QUERY_PROCEDURE_STEPS As String = "qryProcedureSteps"
Public Const QUERY_PROCEDURE_DEVICES As String = "qryProcedureDevices"
Public Const QUERY_CASES_LIST As String = "qryReferenceCasesList"
Public Const QUERY_CASE_DETAIL As String = "qryReferenceCaseDetail"
Public Const QUERY_CASE_PROCEDURES As String = "qryCaseProcedures"
Public Const QUERY_LOOKUP_CATEGORIES As String = "qryLookupCategories"
Public Const QUERY_LOOKUP_TECHNICIANS As String = "qryLookupTechnicians"
Public Const QUERY_LOOKUP_DEVICES As String = "qryLookupDevices"
Public Const QUERY_AUDIT_RECENT As String = "qryAuditRecent"
Public Const QUERY_SETTINGS_LIST As String = "qrySettingsList"
Public Const QUERY_VERSION_PUBLISHED_COUNT As String = "qryPublishedVersionCount"
Public Const QUERY_DOCUMENT_CODE_EXISTS As String = "qryDocumentCodeExists"
Public Const QUERY_PROCEDURE_CODE_EXISTS As String = "qryProcedureCodeExists"
Public Const QUERY_PROCEDURE_VERSION_EXISTS As String = "qryProcedureVersionExists"
Public Const QUERY_LOOKUP_VERSION_STATUSES As String = "qryLookupVersionStatuses"
Public Const QUERY_LOOKUP_DOCUMENT_TYPES As String = "qryLookupDocumentTypes"
Public Const QUERY_LOOKUP_STORAGE_TYPES As String = "qryLookupStorageTypes"
Public Const QUERY_LOOKUP_CASE_STATUSES As String = "qryLookupCaseStatuses"
Public Const QUERY_LOOKUP_CASE_PRIORITIES As String = "qryLookupCasePriorities"
Public Const QUERY_IMPORT_HISTORY As String = "qryImportHistoryList"
Public Const QUERY_REPORTS_LIST As String = "qryReportSopRegister"

' The description of the last data-access failure, for callers that present it
' on screen. A function that answers questions about data should not be the one
' deciding how a failure is announced.
Public LastDataAccessError As String

'------------------------------------------------------------------------------
' OpenParameterisedQuery
'
' Opens a saved QueryDef and binds each supplied parameter by name.
'
' Parameters is a Dictionary of parameter name to value. A parameter named by the
' QueryDef but missing from the dictionary is a programming error and raises
' immediately: silently leaving it at Access's default would return the wrong
' rows without any indication.
'------------------------------------------------------------------------------
Public Function OpenParameterisedQuery( _
    ByVal QueryName As String, _
    Optional ByVal Parameters As Object = Nothing) As DAO.Recordset

    Dim db As DAO.Database
    Dim qdf As DAO.QueryDef
    Dim rs As DAO.Recordset
    Dim parameter As DAO.Parameter
    Dim key As Variant

    On Error GoTo Failed

    Set db = CurrentDb
    Set qdf = db.QueryDefs(QueryName)

    ' Bind every parameter the caller supplied, then confirm the QueryDef does
    ' not declare one that was left unbound. Leaving a parameter unset would let
    ' Access substitute its own default and return the wrong rows silently.
    For Each parameter In qdf.Parameters
        If Parameters Is Nothing Then
            Err.Raise vbObjectError + 1200, "modDataAccess", _
                "Query " & QueryName & " expects parameter '" & parameter.Name & "' but no parameters were supplied."
        ElseIf Not Parameters.Exists(TrimParameterName(parameter.Name)) Then
            Err.Raise vbObjectError + 1201, "modDataAccess", _
                "Query " & QueryName & " expects parameter '" & parameter.Name & "', which was not supplied."
        Else
            parameter.Value = Parameters(TrimParameterName(parameter.Name))
        End If
    Next parameter

    ' A supplied name the QueryDef does not declare is also a bug: it means the
    ' caller and the query have drifted apart.
    If Not Parameters Is Nothing Then
        For Each key In Parameters.Keys
            If ParameterIsDeclared(qdf, CStr(key)) = False Then
                Err.Raise vbObjectError + 1202, "modDataAccess", _
                    "Query " & QueryName & " does not declare parameter '" & key & "'."
            End If
        Next key
    End If

    Set rs = qdf.OpenRecordset(dbOpenSnapshot, dbReadOnly)
    Set OpenParameterisedQuery = rs
    Exit Function

Failed:
    ' Deliberately no MsgBox. This function is reached from form event handlers,
    ' and a modal dialog opened inside Form_Load blocks the very window that is
    ' meant to display it: the application looks frozen, and under COM automation
    ' it stays frozen because nothing can press OK. The build's own verification
    ' hung on exactly that. The failure is raised instead and the caller decides -
    ' frmDashboard writes it into lblStatus, which the user is already looking at.
    LastDataAccessError = "Could not open query '" & QueryName & "'. " & Err.Description
    Debug.Print "DATA ACCESS FAILURE: " & LastDataAccessError
    Set OpenParameterisedQuery = Nothing
    Err.Raise vbObjectError + 1210, "modDataAccess.OpenParameterisedQuery", LastDataAccessError
End Function

'------------------------------------------------------------------------------
' ParameterIsDeclared
'
' True when the QueryDef declares a parameter with the given name. Access
' parameter lookup is case-insensitive, so the comparison is too.
'------------------------------------------------------------------------------
Public Function ParameterIsDeclared(ByVal SourceQueryDef As DAO.QueryDef, ByVal ParameterName As String) As Boolean

    Dim parameter As DAO.Parameter
    Dim expectedName As String

    expectedName = TrimParameterName(ParameterName)
    ParameterIsDeclared = False
    For Each parameter In SourceQueryDef.Parameters
        If StrComp(TrimParameterName(parameter.Name), expectedName, vbTextCompare) = 0 Then
            ParameterIsDeclared = True
            Exit Function
        End If
    Next parameter
End Function

'------------------------------------------------------------------------------
' TrimParameterName
'
' ACE reports a parameter name with the brackets used in the query text:
' [SearchText]. The caller supplies the bare name SearchText, so both sides are
' normalised before they are compared.
'------------------------------------------------------------------------------
Public Function TrimParameterName(ByVal ParameterName As String) As String

    TrimParameterName = Trim$(ParameterName)
    If Left$(TrimParameterName, 1) = "[" And Right$(TrimParameterName, 1) = "]" Then
        TrimParameterName = Mid$(TrimParameterName, 2, Len(TrimParameterName) - 2)
    End If
End Function

'------------------------------------------------------------------------------
' ReadScalarLong
'
' Runs a saved QueryDef and returns the first column of the first row as a Long,
' or the supplied default when the query returns no row. Used by the dashboard
' KPI loader and by the business-rule guards.
'------------------------------------------------------------------------------
Public Function ReadScalarLong( _
    ByVal QueryName As String, _
    Optional ByVal Parameters As Object = Nothing, _
    Optional ByVal DefaultValue As Long = 0) As Long

    Dim rs As DAO.Recordset

    On Error GoTo Failed

    Set rs = OpenParameterisedQuery(QueryName, Parameters)
    If rs Is Nothing Then
        ReadScalarLong = DefaultValue
        Exit Function
    End If

    If rs.EOF Then
        ReadScalarLong = DefaultValue
    Else
        If IsNull(rs.Fields(0).Value) Then
            ReadScalarLong = DefaultValue
        Else
            ReadScalarLong = CLng(rs.Fields(0).Value)
        End If
    End If

    rs.Close
    Exit Function

Failed:
    ' DAO recordsets have no State property - that belongs to ADO, and using it
    ' here is a compile error that stops the whole project compiling. The
    ' recordset is closed under On Error Resume Next instead, which is correct
    ' whether it was opened or not.
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    ReadScalarLong = DefaultValue
End Function

'------------------------------------------------------------------------------
' BuildParameterDictionary
'
' Small helper so callers can write
'     Set p = BuildParameterDictionary("CategoryID", 3)
' instead of five lines of Dictionary setup.
'------------------------------------------------------------------------------
Public Function BuildParameterDictionary( _
    Optional ByVal Name1 As String = "", Optional ByVal Value1 As Variant = Empty, _
    Optional ByVal Name2 As String = "", Optional ByVal Value2 As Variant = Empty, _
    Optional ByVal Name3 As String = "", Optional ByVal Value3 As Variant = Empty) As Object

    Dim parameters As Object
    Set parameters = CreateObject("Scripting.Dictionary")
    parameters.CompareMode = 1   ' TextCompare: parameter names are case-insensitive

    If Len(Name1) > 0 Then parameters.Add Name1, Value1
    If Len(Name2) > 0 Then parameters.Add Name2, Value2
    If Len(Name3) > 0 Then parameters.Add Name3, Value3

    Set BuildParameterDictionary = parameters
End Function
