Attribute VB_Name = "modUi"
Option Compare Database
Option Explicit

'==============================================================================
' modUi
'
' Shared presentation helpers used by the unbound screens. The forms are
' unbound on purpose: their list controls are populated from saved QueryDefs,
' never from SQL assembled with user input.
'
' All query parameters are bound by name through modDataAccess, and every
' write goes through a DAO recordset on a table, so no user text ever becomes
' part of an executable statement.
'==============================================================================

'------------------------------------------------------------------------------
' UiOpenQuery
'
' Convenience wrapper: alternating parameter-name / value pairs.
'------------------------------------------------------------------------------
Public Function UiOpenQuery(ByVal QueryName As String, ParamArray Params() As Variant) As DAO.Recordset

    Set UiOpenQuery = OpenParameterisedQuery(QueryName, UiBindParameters(Params))
End Function

'------------------------------------------------------------------------------
' UiBindParameters
'
' Converts the alternating name/value ParamArray into the dictionary that
' OpenParameterisedQuery requires. A ParamArray cannot be forwarded as another
' ParamArray: the callee would receive one Variant array and report an odd
' parameter count.
'------------------------------------------------------------------------------
Public Function UiBindParameters(ByVal Params As Variant) As Object

    Dim parameters As Object
    Dim index As Long
    Dim lowerBound As Long
    Dim upperBound As Long

    Set parameters = CreateObject("Scripting.Dictionary")
    parameters.CompareMode = 1

    On Error GoTo NoParameters
    lowerBound = LBound(Params)
    upperBound = UBound(Params)
    On Error GoTo Failed

    If ((upperBound - lowerBound + 1) Mod 2) <> 0 Then
        Err.Raise vbObjectError + 1402, "modUi.UiBindParameters", _
            "Parameters must be supplied as alternating name/value pairs."
    End If

    For index = lowerBound To upperBound Step 2
        parameters.Add CStr(Params(index)), Params(index + 1)
    Next index

    Set UiBindParameters = parameters
    Exit Function

NoParameters:
    Set UiBindParameters = parameters
    Exit Function

Failed:
    Err.Raise vbObjectError + 1403, "modUi.UiBindParameters", _
        "Could not bind query parameters: " & Err.Description
End Function

'------------------------------------------------------------------------------
' UiCell
'
' One value as a list-box cell. Access value lists are semicolon delimited, so
' semicolons and line breaks in real text must be flattened or they would shift
' every following column.
'------------------------------------------------------------------------------
Public Function UiCell(ByVal Value As Variant) As String

    Dim text As String

    If IsNull(Value) Or IsEmpty(Value) Then
        UiCell = ""
        Exit Function
    End If

    Select Case VarType(Value)
        Case vbBoolean
            If CBool(Value) Then UiCell = "Yes" Else UiCell = "No"
            Exit Function
        Case vbDate
            UiCell = Format$(CDate(Value), "yyyy-mm-dd")
            Exit Function
        Case vbDouble, vbSingle, vbCurrency, vbDecimal
            UiCell = Format$(Value, "0.##")
            Exit Function
    End Select

    text = CStr(Value)
    text = Replace(text, ";", ",")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    UiCell = text
End Function

'------------------------------------------------------------------------------
' UiFillList
'
' Fills a value-list list box from a saved QueryDef. FieldList is a
' semicolon-separated list of column names to display, in order. The caller
' decides which column is hidden (usually the identity column).
'------------------------------------------------------------------------------
Public Sub UiFillList(ByVal Target As Object, ByVal QueryName As String, _
                      ByVal FieldList As String, ParamArray Params() As Variant)

    Dim rs As DAO.Recordset
    Dim fields() As String
    Dim fieldName As Variant
    Dim row As String
    Dim index As Long

    fields = Split(FieldList, ";")

    On Error GoTo Failed

    ' RemoveAll blocks Access on combos and list boxes created with the default
    ' Table/Query row source. Clearing RowSource is equivalent and safe.
    Target.RowSourceType = "Value List"
    Target.RowSource = ""

    Set rs = OpenParameterisedQuery(QueryName, UiBindParameters(Params))
    Do While Not rs.EOF
        row = ""
        For index = LBound(fields) To UBound(fields)
            fieldName = Trim$(fields(index))
            If Len(row) > 0 Then row = row & ";"
            row = row & UiCell(rs.Fields(CStr(fieldName)).Value)
        Next index
        Target.AddItem row
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing

    If Target.ListCount > 0 Then
        Target.Selected(0) = True
        Target.Value = Target.ItemData(0)
    End If
    Exit Sub

Failed:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1400, "modUi.UiFillList", _
        "Could not load " & QueryName & ": " & Err.Description
End Sub

'------------------------------------------------------------------------------
' UiFillCombo
'
' Same contract as UiFillList, but ColumnCount is applied to a combo box and no
' row is preselected.
'------------------------------------------------------------------------------
Public Sub UiFillCombo(ByVal Target As Object, ByVal QueryName As String, _
                       ByVal FieldList As String, ParamArray Params() As Variant)

    Dim rs As DAO.Recordset
    Dim fields() As String
    Dim row As String
    Dim index As Long

    fields = Split(FieldList, ";")

    On Error GoTo Failed

    ' Forms are unbound and their list controls are also unbound: the form
    ' builder must leave ControlSource empty, because CreateControl's fifth
    ' argument is ColumnName. A control bound to a non-existent field raises
    ' runtime error 2424 and leaves Access modal.
    Target.RowSourceType = "Value List"
    Target.RowSource = ""

    ' Params arrives as one Variant array, so it cannot be passed to another
    ' ParamArray: the callee would see a single argument. Bind it here.
    Set rs = OpenParameterisedQuery(QueryName, UiBindParameters(Params))
    Do While Not rs.EOF
        row = ""
        For index = LBound(fields) To UBound(fields)
            If Len(row) > 0 Then row = row & ";"
            row = row & UiCell(rs.Fields(Trim$(fields(index))).Value)
        Next index
        Target.AddItem row
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
    Exit Sub

Failed:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1401, "modUi.UiFillCombo", _
        "Could not load " & QueryName & ": " & Err.Description
End Sub

'------------------------------------------------------------------------------
' UiSelectedId
'
' Reads the identity column of the selected row. Identity columns are rendered
' with zero width, so the first visible column is never the key.
'------------------------------------------------------------------------------
Public Function UiSelectedId(ByVal Target As Object, Optional ByVal Column As Long = 0) As Long

    If Target.ListIndex < 0 Then
        UiSelectedId = 0
        Exit Function
    End If

    If Len(Target.Column(Column)) = 0 Then
        UiSelectedId = 0
    Else
        UiSelectedId = CLng(Target.Column(Column))
    End If
End Function

'------------------------------------------------------------------------------
' UiNavigate
'
' Opens another screen and closes the caller. Never used from Form_Load.
'------------------------------------------------------------------------------
Public Sub UiNavigate(ByVal TargetForm As String, ByVal SourceForm As String)

    If TargetForm = SourceForm Then Exit Sub

    DoCmd.OpenForm TargetForm, acNormal
    DoCmd.Close acForm, SourceForm, acSaveNo
End Sub

'------------------------------------------------------------------------------
' UiText
'
' Trimmed text for a control value, safe against Null.
'------------------------------------------------------------------------------
Public Function UiText(ByVal Value As Variant) As String

    If IsNull(Value) Or IsEmpty(Value) Then
        UiText = ""
    Else
        UiText = Trim$(CStr(Value))
    End If
End Function

'------------------------------------------------------------------------------
' UiDateOrNull
'
' Returns Null when the text cannot be parsed, so a bad date is refused by the
' caller rather than written as a wrong date.
'------------------------------------------------------------------------------
Public Function UiDateOrNull(ByVal Value As Variant) As Variant

    Dim text As String

    text = UiText(Value)
    If Len(text) = 0 Then
        UiDateOrNull = Null
    ElseIf IsDate(text) Then
        UiDateOrNull = CDate(text)
    Else
        UiDateOrNull = Empty
    End If
End Function

'------------------------------------------------------------------------------
' UiEnsureFolder
'
' MkDir does not create intermediate directories; the export target needs two.
'------------------------------------------------------------------------------
Public Sub UiEnsureFolder(ByVal FolderPath As String)

    Dim parts() As String
    Dim current As String
    Dim index As Long
    Dim separator As String

    If Len(FolderPath) = 0 Then Exit Sub
    If Dir$(FolderPath, vbDirectory) <> "" Then Exit Sub

    separator = Application.PathSeparator
    parts = Split(FolderPath, separator)

    If Left$(FolderPath, 2) = "\\" Then
        current = separator & separator & parts(2)
        index = 3
    ElseIf InStr(parts(0), ":") > 0 Then
        current = parts(0) & separator
        index = 1
    Else
        current = ""
        index = 0
    End If

    For index = index To UBound(parts)
        If Len(parts(index)) > 0 Then
            If Right$(current, 1) <> separator Then current = current & separator
            current = current & parts(index)
            If Dir$(current, vbDirectory) = "" Then MkDir current
        End If
    Next index
End Sub

'------------------------------------------------------------------------------
' UiExportReport
'
' Exports one of the saved reports to PDF under the build's export directory.
'------------------------------------------------------------------------------
Public Function UiExportReport(ByVal ReportName As String, ByRef ExportPath As String) As Boolean

    Dim folder As String
    Dim fileName As String

    On Error GoTo Failed

    folder = CurrentProject.Path & Application.PathSeparator & "exports"
    UiEnsureFolder folder

    fileName = ReportName & "-" & Format$(Now, "yyyymmdd-hhnnss") & ".pdf"
    ExportPath = folder & Application.PathSeparator & fileName

    DoCmd.OutputTo acOutputReport, ReportName, acFormatPDF, ExportPath, False
    UiExportReport = True
    Exit Function

Failed:
    ExportPath = ""
    UiExportReport = False
End Function
