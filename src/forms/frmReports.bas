Option Compare Database
Option Explicit

'==============================================================================
' frmReports - the report centre.
'
' Three native reports exist in the database, bound to their saved queries.
' Preview opens the report and Export writes a PDF through modUi. The report
' catalogue is declared here once, not discovered from control names.
'==============================================================================

Private mSelectedReport As String

Private Sub Form_Load()

    Me!lstReports.ColumnCount = 3
    Me!lstReports.ColumnWidths = "5cm;7cm;6cm"
    UiListHeaders Me!lstReports, "Report;Description;Query", "lstReportsHead"
    Me!lstReports.RowSourceType = "Value List"
    Me!lstReports.RowSource = ""
    Me!lstReports.AddItem "rptDocumentCatalogue;Document catalogue;qryReportDocumentCatalog"
    Me!lstReports.AddItem "rptSopRegister;Standard operating procedures;qryReportSopRegister"
    Me!lstReports.AddItem "rptReviewAgenda;Review agenda;qryReportDocumentsPendingReview"

    ' No row is preselected: the dark highlight hides the row's own text, and a
    ' report must be a deliberate choice. Preview and Export both refuse until
    ' one is picked.
    mSelectedReport = ""

    Me!lblExport.Caption = "Choose a report, preview it, or export it to PDF."
End Sub

Private Sub lstReports_AfterUpdate()

    Dim row As Long

    row = Me!lstReports.ListIndex
    If row < 0 Then Exit Sub
    mSelectedReport = Me!lstReports.Column(0)
End Sub

Private Sub cmdPreview_Click()

    If Len(mSelectedReport) = 0 Then
        Me!lblExport.Caption = "Select a report first."
        Exit Sub
    End If

    On Error GoTo Failed
    DoCmd.OpenReport mSelectedReport, acViewPreview
    Exit Sub

Failed:
    Me!lblExport.Caption = "The report could not be previewed: " & Err.Description
End Sub

Private Sub cmdExport_Click()

    Dim exportPath As String

    If Len(mSelectedReport) = 0 Then
        Me!lblExport.Caption = "Select a report first."
        Exit Sub
    End If

    If Not UiExportReport(mSelectedReport, exportPath) Then
        Me!lblExport.Caption = "The report could not be exported."
        Exit Sub
    End If

    Me!lblExport.Caption = "Exported " & mSelectedReport & " to " & exportPath
    WriteAuditEntry ACTION_UPDATE, "rptReports", 0, _
        "Exported " & mSelectedReport & " to " & exportPath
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

Private Sub cmdSettings_Click()
    OpenSettings
End Sub
