Option Compare Database
Option Explicit

'==============================================================================
' frmProcedureDetails - one SOP with its ordered steps and coverage.
'
' The identity is carried by TempVars("mtkmProcedureID"), the stable
' procedure row. Its current published version comes from qryProceduresList,
' then the detail and steps come from saved queries.
'==============================================================================

Private mProcedureID As Long
Private mProcedureVersionID As Long
Private mVersionID As Long
Private mStepCount As Long
Private mDeviceCount As Long

Private Sub Form_Load()

    ' Both grids are configured before the identity guard: the screen must look
    ' composed even when it is opened without a procedure.
    Me!lstSteps.ColumnCount = 5
    ' Five columns inside the list's 12200 twips (21.5cm).
    Me!lstSteps.ColumnWidths = "1.2cm;4.2cm;8.2cm;5.6cm;2cm"
    UiListHeaders Me!lstSteps, "#;Step;Instructions;Expected result;Required", "lstStepsHead"
    Me!lstSteps.BoundColumn = 1

    Me!lstDevices.ColumnCount = 3
    Me!lstDevices.ColumnWidths = "4.4cm;5.4cm;4.2cm"
    UiListHeaders Me!lstDevices, "Manufacturer;Model;Type", "lstDevicesHead"
    Me!lstDevices.BoundColumn = 1

    If Not IsNumeric(TempVars("mtkmProcedureID").Value) Then
        Me!lblStatus.Caption = "No procedure was selected."
        Exit Sub
    End If

    mProcedureID = CLng(TempVars("mtkmProcedureID").Value)

    LoadProcedure
End Sub

Private Sub LoadProcedure()

    Dim rs As DAO.Recordset

    On Error GoTo Failed

    Set rs = UiOpenQuery(QUERY_PROCEDURES_LIST, _
                         "SearchText", "", "CategoryID", 0&, _
                         "StatusFilter", "", "IncludeInactive", True)

    Do While Not rs.EOF
        If CLng(rs!ProcedureID) = mProcedureID Then
            mVersionID = CLng(Nz(rs!VersionID, 0))
            mProcedureVersionID = CLng(Nz(rs!ProcedureVersionID, 0))
            mStepCount = CLng(Nz(rs!StepCount, 0))
            mDeviceCount = CLng(Nz(rs!DeviceCount, 0))

            Me!lblHeader.Caption = rs!ProcedureCode & " - " & rs!DocumentTitle
            Me!lblVersion.Caption = Nz(rs!VersionNumber, "-")
            Me!lblStatusText.Caption = Nz(rs!VersionStatus, "Draft")
            Me!txtEstimated.Value = Nz(rs!EstimatedMinutes, 0)
            Me!lblSteps.Caption = CStr(mStepCount)
            Me!lblDevices.Caption = CStr(mDeviceCount)
            Me!txtObjective.Value = ProcedureField(mProcedureVersionID, "ProcedureObjective")
            rs.Close
            LoadSteps
            LoadDevices
            Exit Sub
        End If
        rs.MoveNext
    Loop
    rs.Close

    Me!lblStatus.Caption = "The selected procedure is no longer available."
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The procedure could not be loaded: " & Err.Description
End Sub

Private Function ProcedureField(ByVal ProcedureVersionID As Long, ByVal FieldName As String) As String

    Dim rs As DAO.Recordset

    If ProcedureVersionID <= 0 Then Exit Function

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_PROCEDURE_DETAIL, "ProcedureVersionID", ProcedureVersionID)
    If Not rs.EOF Then ProcedureField = Nz(rs.Fields(FieldName).Value, "")
    rs.Close
    Exit Function

Failed:
    ProcedureField = ""
End Function

Private Sub LoadSteps()

    Me!lstSteps.RowSourceType = "Value List"
    Me!lstSteps.RowSource = ""

    If mProcedureVersionID <= 0 Then Exit Sub

    On Error GoTo Failed
    UiFillList Me!lstSteps, QUERY_PROCEDURE_STEPS, _
               "StepNumber;StepTitle;StepInstructions;ExpectedResult;IsMandatory", _
               "ProcedureVersionID", mProcedureVersionID
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The steps could not be loaded: " & Err.Description
End Sub

Private Sub LoadDevices()

    Me!lstDevices.RowSourceType = "Value List"
    Me!lstDevices.RowSource = ""

    If mProcedureVersionID <= 0 Then Exit Sub

    On Error GoTo Failed
    UiFillList Me!lstDevices, QUERY_PROCEDURE_DEVICES, _
               "Manufacturer;ModelName;DeviceType", _
               "ProcedureVersionID", mProcedureVersionID
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The device coverage could not be loaded: " & Err.Description
End Sub

Private Sub cmdSave_Click()

    Dim rs As DAO.Recordset
    Dim estimated As Long

    If mProcedureVersionID <= 0 Then
        Me!lblStatus.Caption = "This procedure has no structured version to save."
        Exit Sub
    End If

    estimated = CLng(Nz(Me!txtEstimated.Value, 0))
    If estimated < 0 Then
        Me!lblStatus.Caption = "The estimated minutes cannot be negative."
        Exit Sub
    End If

    On Error GoTo Failed
    Set rs = CurrentDb.OpenRecordset("tblProcedureVersions", dbOpenDynaset)
    rs.FindFirst "ProcedureVersionID = " & mProcedureVersionID
    If rs.NoMatch Then
        Me!lblStatus.Caption = "The procedure content row was not found."
        rs.Close
        Exit Sub
    End If

    rs.Edit
    If estimated = 0 Then
        rs!EstimatedMinutes = Null
    Else
        rs!EstimatedMinutes = estimated
    End If
    rs!ProcedureObjective = UiText(Me!txtObjective.Value)
    rs.Update
    rs.Close

    WriteAuditEntry ACTION_UPDATE, "tblProcedureVersions", mProcedureVersionID, _
        "Procedure content updated."
    Me!lblStatus.Caption = "Procedure saved."
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The procedure could not be saved: " & Err.Description
End Sub

Private Sub cmdAddStep_Click()

    Dim title As String
    Dim instructions As String
    Dim stepNumber As Long

    If mProcedureVersionID <= 0 Then
        Me!lblStatus.Caption = "This procedure has no structured version for steps."
        Exit Sub
    End If

    title = Trim$(InputBox("Step title:", "Add step"))
    If Len(title) = 0 Then Exit Sub
    instructions = Trim$(InputBox("Step instructions:", "Add step"))

    stepNumber = NextStepNumber()
    If Not IsStepNumberAvailable(mProcedureVersionID, stepNumber) Then
        Me!lblStatus.Caption = "Step number " & stepNumber & " is already in use."
        Exit Sub
    End If

    InsertStep stepNumber, title, instructions
    LoadSteps
End Sub

Private Function NextStepNumber() As Long

    Dim rs As DAO.Recordset
    Dim highest As Long

    On Error GoTo Failed
    Set rs = UiOpenQuery(QUERY_PROCEDURE_STEPS, "ProcedureVersionID", mProcedureVersionID)
    Do While Not rs.EOF
        If CLng(Nz(rs!StepNumber, 0)) > highest Then highest = CLng(rs!StepNumber)
        rs.MoveNext
    Loop
    rs.Close
    NextStepNumber = highest + 1
    Exit Function

Failed:
    NextStepNumber = 1
End Function

Private Sub InsertStep(ByVal StepNumber As Long, ByVal Title As String, ByVal Instructions As String)

    Dim rs As DAO.Recordset

    On Error GoTo Failed
    Set rs = CurrentDb.OpenRecordset("tblProcedureSteps", dbOpenDynaset)
    rs.AddNew
    rs!ProcedureVersionID = mProcedureVersionID
    rs!StepNumber = StepNumber
    rs!StepTitle = Left$(Title, 200)
    rs!StepInstructions = Instructions
    rs!IsMandatory = True
    rs.Update
    rs.Close

    WriteAuditEntry ACTION_CREATE, "tblProcedureSteps", mProcedureVersionID, _
        "Step " & StepNumber & " added."
    Me!lblStatus.Caption = "Step " & StepNumber & " added."
    Exit Sub

Failed:
    Me!lblStatus.Caption = "The step could not be added: " & Err.Description
End Sub

Private Sub cmdPublish_Click()

    Dim reason As String

    If mVersionID <= 0 Then
        Me!lblStatus.Caption = "This procedure has no version to publish."
        Exit Sub
    End If

    If Not PromoteVersion(mVersionID, reason) Then
        Me!lblStatus.Caption = reason
        Exit Sub
    End If

    Me!lblStatus.Caption = "Version published."
    LoadProcedure
End Sub

Private Sub cmdBack_Click()
    OpenProcedures
End Sub

Private Sub cmdOpenReports_Click()
    OpenReports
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
