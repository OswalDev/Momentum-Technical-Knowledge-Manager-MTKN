Attribute VB_Name = "modNavigation"
Option Compare Database
Option Explicit

'==============================================================================
' modNavigation
'
' One place where each screen knows how to reach every other screen. The
' dashboard, the registers and the reports centre all bind to this list, so
' adding a screen is a one-line change instead of an edit in eight forms.
'==============================================================================

Public Sub NavigateTo(ByVal FormName As String, ByVal Caller As String)

    On Error GoTo Failed
    UiNavigate FormName, Caller
    Exit Sub

Failed:
    MsgBox "The screen '" & FormName & "' could not be opened: " & Err.Description, _
           vbExclamation, "Momentum Technical Knowledge Manager"
End Sub

Public Sub OpenDocuments()
    NavigateTo "frmDocuments", Screen.ActiveForm.Name
End Sub

Public Sub OpenProcedures()
    NavigateTo "frmProcedures", Screen.ActiveForm.Name
End Sub

Public Sub OpenKnowledgeBase()
    NavigateTo "frmKnowledgeBase", Screen.ActiveForm.Name
End Sub

Public Sub OpenReferenceCases()
    NavigateTo "frmReferenceCases", Screen.ActiveForm.Name
End Sub

Public Sub OpenVersionControl()
    NavigateTo "frmVersionControl", Screen.ActiveForm.Name
End Sub

Public Sub OpenReports()
    NavigateTo "frmReports", Screen.ActiveForm.Name
End Sub

Public Sub OpenSettings()
    NavigateTo "frmSettings", Screen.ActiveForm.Name
End Sub

Public Sub OpenDashboard()
    NavigateTo "frmDashboard", Screen.ActiveForm.Name
End Sub

Public Sub OpenDocumentDetails(ByVal DocumentID As Long, ByVal Caller As String)

    If DocumentID <= 0 Then
        MsgBox "Select a document first.", vbInformation, "Momentum Technical Knowledge Manager"
        Exit Sub
    End If

    TempVars.Add "mtkmDocumentID", CLng(DocumentID)
    DoCmd.OpenForm "frmDocumentDetails", acNormal
    DoCmd.Close acForm, Caller, acSaveNo
End Sub

Public Sub OpenDocumentReader(ByVal DocumentID As Long, ByVal VersionID As Long, ByVal Caller As String)

    If DocumentID <= 0 Or VersionID <= 0 Then
        MsgBox "Select a document version first.", vbInformation, "Momentum Technical Knowledge Manager"
        Exit Sub
    End If

    TempVars.Add "mtkmDocumentID", CLng(DocumentID)
    TempVars.Add "mtkmVersionID", CLng(VersionID)
    TempVars.Add "mtkmReaderSource", Caller
    DoCmd.OpenForm "frmDocumentReader", acNormal
    DoCmd.Close acForm, Caller, acSaveNo
End Sub
